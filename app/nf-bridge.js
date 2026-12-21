// @ts-check
/* ============================================================
 * Sheet Workbench — NumberFlow Bridge (app/nf-bridge.js)
 *
 * Bridges formatted numeric strings (PL & EN locales, spaces/commas, minus sign,
 * optional currency/unit suffix) to <number-flow> (app/nf-engine.js):
 *  - verbatim el.textContent via unslotted light DOM
 *  - single-knob proportional timing via CSS --nf-base-ms / --nf-speed (~260ms default)
 *  - zero spin from 0 on initial mount (animates only on real value changes)
 *  - full prefers-reduced-motion: reduce compliance
 * ============================================================ */
const SwbNumberFlow = (() => {
  const DEFAULT_BASE_MS = 260;
  const SPRING_EASING = "linear(0,.005,.0187,.0394,.0655,.0958,.1292,.1648,.2018,.2396,.2777,.3157,.3533,.39,.4258,.4605,.4939,.526,.5567,.5859,.6137,.6401,.665,.6885,.7106,.7314,.7509,.7692,.7863,.8023,.8172,.8311,.8441,.8561,.8673,.8777,.8874,.8963,.9046,.9122,.9193,.9259,.9319,.9375,.9427,.9475,.9518,.9559,.9596,.963,.9662,.9691,.9718,.9742,.9765,.9785,.9804,.9822,.9838,.9852,.9866,.9878,.9889,.99,.9909,.9918,.9926,.9933,.994,.9946,.9952,.9957,.9961,.9966,.9969,.9973,.9976,.9979,.9982,.9984,.9987,.9989,.9991,.9992,.9994,.9995,.9997,.9998,.9999,1)";
  const PL_RE = /^([≈$€£¥₴₹\s]*)([−+-])?(\s*)(\d+(?:[\s\u00a0\u202f]\d{3})*)(?:([.,])(\d+))?([^0-9]*)$/;
  const EN_RE = /^([≈$€£¥₴₹\s]*)([−+-])?(\s*)(\d+(?:,\d{3})*)(?:(\.)(\d+))?([^0-9]*)$/;
  const POST_OK_RE = /^(?:$|[\s\u00a0\u202f%°′″€$£¥₴₹‰]|(?:zł|PLN|EUR|USD|GBP|CHF)\b)/i;

  /**
   * @param {string} raw
   * @param {number} fallback
   */
  function parseCssMs(raw, fallback) {
    const m = /^([\d.]+)\s*(m?s)$/i.exec(String(raw || "").trim());
    if (!m) return fallback;
    const v = parseFloat(m[1]) * (m[2].toLowerCase() === "s" ? 1000 : 1);
    return Number.isFinite(v) && v > 0 ? v : fallback;
  }

  /**
   * @param {Element | null} el
   * @param {number} [fallback]
   */
  function readMs(el, fallback) {
    const def = fallback || DEFAULT_BASE_MS;
    if (typeof getComputedStyle === "function" && el && el.isConnected) {
      const cs = getComputedStyle(el);
      const base = parseCssMs(cs.getPropertyValue("--nf-base-ms"), def);
      let spd = parseFloat(cs.getPropertyValue("--nf-speed"));
      if (!Number.isFinite(spd) || spd <= 0) spd = 1;
      return Math.max(80, Math.min(1800, Math.round(base / spd)));
    }
    return def;
  }

  function reducedMotion() {
    return typeof window !== "undefined"
      && typeof window.matchMedia === "function"
      && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
  }

  /**
   * Parse a formatted single-number string (PL or EN) into <number-flow> data.
   * Returns null for non-numeric strings (e.g. "3×2", dates, errors, multi-line).
   * @param {string} text
   * @param {string} [lang]
   */
  function parseData(text, lang) {
    const s = String(text == null ? "" : text);
    if (!s || s.indexOf("\n") >= 0) return null;
    const useEn = lang === "en" || (lang == null && typeof currentLang === "string" && currentLang === "en");
    let m = useEn ? EN_RE.exec(s) : PL_RE.exec(s);
    let isEnGroup = useEn && !!m;
    if (!m && useEn) {
      m = PL_RE.exec(s);
      isEnGroup = false;
    } else if (!m && !useEn) {
      // Also accept English-formatted numbers with multiple commas or comma+dot
      if (/,\d{3}(?:,\d{3}|\.)/.test(s)) {
        m = EN_RE.exec(s);
        isEnGroup = !!m;
      }
    }
    if (!m) return null;

    const preRaw = m[1] || "";
    const sign = m[2] || "";
    const signGap = m[3] || "";
    const intRaw = m[4] || "";
    const dec = m[5] || "";
    const fracRaw = m[6] || "";
    const postRaw = m[7] || "";
    if (!intRaw || !POST_OK_RE.test(postRaw.trimStart())) return null;

    /** @type {Record<string, number>} */
    const counts = {};
    /** @param {string} type */
    function keyOf(type) {
      counts[type] = (counts[type] != null ? counts[type] : -1) + 1;
      return `${type}:${counts[type]}`;
    }

    /**
     * @param {any[]} arr
     * @param {string} str
     * @param {string} keyPrefix
     */
    function pushSpace(arr, str, keyPrefix) {
      for (let i = 0; i < str.length; i++) {
        const sc = str.charAt(i);
        const st = sc === "\u00a0" || sc === "\u202f" ? "group" : "space";
        arr.push({ type: st, value: sc, key: keyOf(keyPrefix) });
      }
    }

    /** @type {any[]} */
    const pre = [];
    for (let i = 0; i < preRaw.length; i++) {
      const ch = preRaw.charAt(i);
      if (/\s/.test(ch)) pushSpace(pre, ch, "presep");
      else pre.push({ type: "prefix", value: ch, key: keyOf("prefix") });
    }
    if (sign) pre.push({ type: "sign", value: sign, key: keyOf("sign") });
    if (signGap) pushSpace(pre, signGap, "presep");

    // Integer digits & thousands separators keyed right-to-left
    /** @type {any[]} */
    const intParts = [];
    for (let j = intRaw.length - 1; j >= 0; j--) {
      const c = intRaw.charAt(j);
      if (c >= "0" && c <= "9") {
        const k = keyOf("integer");
        intParts.unshift({ type: "integer", value: parseInt(c, 10), key: k, pos: counts.integer });
      } else {
        intParts.unshift({ type: "group", value: isEnGroup ? c : "\u00a0", key: keyOf("group") });
      }
    }

    /** @type {any[]} */
    const fraction = [];
    if (dec) {
      fraction.push({ type: "decimal", value: dec, key: keyOf("decimal") });
      for (let f = 0; f < fracRaw.length; f++) {
        const fk = keyOf("fraction");
        fraction.push({ type: "fraction", value: parseInt(fracRaw.charAt(f), 10), key: fk, pos: -1 - counts.fraction });
      }
    }

    /** @type {any[]} */
    const post = [];
    if (postRaw) {
      const spMatch = /^([\s\u00a0\u202f]+)(.*)$/.exec(postRaw);
      if (spMatch) {
        pushSpace(post, spMatch[1], "postsep");
        if (spMatch[2]) post.push({ type: "suffix", value: spMatch[2], key: keyOf("suffix") });
      } else {
        post.push({ type: "suffix", value: postRaw, key: keyOf("suffix") });
      }
    }

    const cleanInt = intRaw.replace(/[\s\u00a0\u202f,]/g, "");
    const numStr = (sign === "−" || sign === "-" ? "-" : "") + cleanInt + (fracRaw ? `.${fracRaw}` : "");
    let val = parseFloat(numStr);
    if (!Number.isFinite(val)) val = 0;

    return {
      pre,
      integer: intParts,
      fraction,
      post,
      valueAsString: s,
      value: val,
    };
  }

  function isAvailable() {
    return typeof customElements !== "undefined" && !!customElements.get("number-flow");
  }

  /**
   * @param {any} nf
   * @param {Element} hostEl
   */
  function applyTiming(nf, hostEl) {
    const dur = readMs(hostEl, DEFAULT_BASE_MS);
    nf.transformTiming = { duration: dur, easing: SPRING_EASING };
    nf.spinTiming = undefined;
    nf.opacityTiming = { duration: Math.round(dur * 0.5), easing: "ease-out" };
    return dur;
  }

  /**
   * Sync a container element with <number-flow>.
   * Keeps verbatim el.textContent via unslotted light DOM.
   * Never animates from 0 on first mount; animates only on real value changes.
   *
   * @param {Element | null} el
   * @param {string} nextText
   * @param {{ animate?: boolean, willChange?: boolean, lang?: string }} [opts]
   * @returns {boolean} true if rendered with <number-flow>, false if caller should use plain text
   */
  function sync(el, nextText, opts) {
    if (!el || !isAvailable()) return false;
    const raw = String(nextText == null ? "" : nextText);
    const o = opts || {};
    const data = parseData(raw, o.lang);
    if (!data) {
      if (el.firstElementChild && el.firstElementChild.tagName === "NUMBER-FLOW") {
        el.textContent = raw;
      }
      return false;
    }

    const animate = o.animate !== false && !reducedMotion();
    let nf = el.childNodes.length === 1 && el.firstChild && el.firstChild.nodeType === 1
      && /** @type {Element} */ (el.firstChild).tagName === "NUMBER-FLOW"
      ? /** @type {any} */ (el.firstChild)
      : null;

    let createdNow = false;
    if (!nf) {
      el.textContent = "";
      nf = document.createElement("number-flow");
      nf.respectMotionPreference = true;
      if (o.willChange) nf.willChange = true;
      nf.animated = false;
      el.appendChild(nf);
      createdNow = true;
    } else if (nf.textContent === data.valueAsString) {
      return true;
    }

    applyTiming(nf, el);
    nf.textContent = data.valueAsString;
    nf.animated = !createdNow && animate;
    nf.data = data;
    return true;
  }

  return {
    DEFAULT_BASE_MS,
    readMs,
    parseData,
    isAvailable,
    sync,
  };
})();

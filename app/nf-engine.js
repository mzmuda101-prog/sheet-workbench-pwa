// @ts-check
/* ============================================================
 * Sheet Workbench — Compositor-Only NumberFlow Engine (app/nf-engine.js)
 *
 * Zero-dependency <number-flow> custom element engineered for 100% GPU animation:
 *  - 1 DOM text node per digit (21-row 0..9 strip during spin, 1 char at rest)
 *  - ZERO @property / inherited CSS custom properties, ZERO CSS mod()/round()
 *  - Direct WAAPI translate3d + opacity with composite: 'replace' (120 Hz interruptible)
 *  - 2-layer GPU counter-slide curtain (overflow: clip + translate3d ±dx)
 *  - Closed Shadow DOM + unslotted light DOM -> el.textContent stays 100% verbatim
 * ============================================================ */
(() => {
  if (typeof window === "undefined" || typeof document === "undefined" || typeof HTMLElement === "undefined") return;
  if (typeof customElements === "undefined" || customElements.get("number-flow")) return;

  // Critically-damped spring (w=9.22) normalized to [0, 1]
  const DEFAULT_SPRING = "linear(0,.005,.0187,.0394,.0655,.0958,.1292,.1648,.2018,.2396,.2777,.3157,.3533,.39,.4258,.4605,.4939,.526,.5567,.5859,.6137,.6401,.665,.6885,.7106,.7314,.7509,.7692,.7863,.8023,.8172,.8311,.8441,.8561,.8673,.8777,.8874,.8963,.9046,.9122,.9193,.9259,.9319,.9375,.9427,.9475,.9518,.9559,.9596,.963,.9662,.9691,.9718,.9742,.9765,.9785,.9804,.9822,.9838,.9852,.9866,.9878,.9889,.99,.9909,.9918,.9926,.9933,.994,.9946,.9952,.9957,.9961,.9966,.9969,.9973,.9976,.9979,.9982,.9984,.9987,.9989,.9991,.9992,.9994,.9995,.9997,.9998,.9999,1)";
  const FALLBACK_EASE = "cubic-bezier(0.22, 1, 0.36, 1)";
  const SUPPORTS_LINEAR = (() => {
    try {
      const a = document.createElement("div").animate({ opacity: [0, 1] }, { duration: 1, easing: "linear(0, 1)" });
      a.cancel();
      return true;
    } catch {
      return false;
    }
  })();
  const REDUCED_MQ = typeof matchMedia === "function" ? matchMedia("(prefers-reduced-motion: reduce)") : null;

  const STEP_EM = 1.55;
  const STRIP_21 = (() => {
    const rows = [];
    for (let i = 0; i < 21; i++) rows.push(String(i % 10));
    return rows.join("\n");
  })();

  const SHADOW_CSS = [
    ":host{display:inline-block;direction:ltr;white-space:nowrap;line-height:inherit;vertical-align:baseline}",
    ".nf-root{display:inline-flex;align-items:baseline;position:relative;isolation:isolate}",
    ".nf-clip{display:inline-flex;align-items:baseline;position:relative;padding-block:0.4em;margin-block:-0.4em}",
    ".nf-clip.is-curtain{overflow:clip;padding-right:var(--nf-clip-r,0px);margin-right:calc(-1 * var(--nf-clip-r,0px))}",
    ".nf-sec{display:inline-flex;align-items:baseline;position:relative}",
    ".nf-item{display:inline-block;position:relative;line-height:inherit}",
    ".nf-digit{text-align:center}",
    ".nf-sizer{display:inline-block;visibility:hidden;line-height:1}",
    ".nf-reel{position:absolute;top:calc(-1 * var(--number-flow-mask-height,0.32em));bottom:calc(-1 * var(--number-flow-mask-height,0.32em));left:-0.06em;right:-0.06em;pointer-events:none}",
    ".nf-digit.is-spinning .nf-reel{overflow:hidden;",
    "-webkit-mask-image:linear-gradient(to bottom,transparent 0,rgba(0,0,0,0.32) calc(var(--number-flow-mask-height,0.32em) * 0.48),#000 var(--number-flow-mask-height,0.32em),#000 calc(100% - var(--number-flow-mask-height,0.32em)),rgba(0,0,0,0.32) calc(100% - var(--number-flow-mask-height,0.32em) * 0.48),transparent 100%);",
    "mask-image:linear-gradient(to bottom,transparent 0,rgba(0,0,0,0.32) calc(var(--number-flow-mask-height,0.32em) * 0.48),#000 var(--number-flow-mask-height,0.32em),#000 calc(100% - var(--number-flow-mask-height,0.32em)),rgba(0,0,0,0.32) calc(100% - var(--number-flow-mask-height,0.32em) * 0.48),transparent 100%)}",
    ".nf-strip{position:absolute;top:calc(50% - 0.775em);left:0;right:0;text-align:center;line-height:1.55;white-space:pre;pointer-events:none}",
    ".nf-sym{white-space:pre;line-height:1}",
    ".nf-exit{position:absolute;pointer-events:none;z-index:-1}",
    ":host([data-will-change]) .nf-clip,:host([data-will-change]) .nf-num,:host([data-will-change]) .nf-item,:host([data-will-change]) .nf-strip{will-change:transform}",
  ].join("");

  /** @param {string | undefined} easing */
  function safeEasing(easing) {
    if (!easing) return SUPPORTS_LINEAR ? DEFAULT_SPRING : FALLBACK_EASE;
    if (!SUPPORTS_LINEAR && String(easing).indexOf("linear(") === 0) return FALLBACK_EASE;
    return easing;
  }

  /** @param {Element} el */
  function readTranslateYPx(el) {
    const tr = getComputedStyle(el).transform;
    if (!tr || tr === "none") return 0;
    const m3 = /^matrix3d\(([^)]+)\)$/.exec(tr);
    if (m3) return parseFloat(m3[1].split(",")[13]) || 0;
    const m2 = /^matrix\(([^)]+)\)$/.exec(tr);
    if (m2) return parseFloat(m2[1].split(",")[5]) || 0;
    return 0;
  }

  /**
   * @param {number} startVal
   * @param {number} next
   * @param {number} trend
   * @returns {{ fromIdx: number, toIdx: number } | null}
   */
  function calcSpinRange(startVal, next, trend) {
    const curMod = ((startVal % 10) + 10) % 10;
    const rawDiff = next - curMod;
    if (Math.abs(rawDiff) < 0.001 || Math.abs(Math.abs(rawDiff) - 10) < 0.001) return null;
    let dir = trend;
    if (!dir) {
      const shortest = ((rawDiff + 15) % 10) - 5;
      dir = shortest >= 0 ? 1 : -1;
    }
    if (dir > 0) {
      const distUp = rawDiff < 0 ? rawDiff + 10 : rawDiff;
      const toUp = 10 + next;
      return { fromIdx: toUp - distUp, toIdx: toUp };
    }
    const distDn = rawDiff > 0 ? rawDiff - 10 : rawDiff;
    const toDn = next;
    return { fromIdx: toDn - distDn, toIdx: toDn };
  }

  /** @param {Animation | null | undefined} a */
  function cancelAnim(a) {
    if (a) { try { a.cancel(); } catch {} }
  }

  /**
   * @typedef {{ type: string, value: string | number, key: string, pos?: number }} NFPart
   * @typedef {{ el: HTMLSpanElement, isDigit: boolean, strip: HTMLSpanElement | null, sizer: HTMLSpanElement | null, value: string | number, key: string, sec: string, exiting: boolean, spinning: boolean, flipAnim: Animation | null, spinAnim: Animation | null }} NFEntry
   */

  class NumberFlowElement extends HTMLElement {
    constructor() {
      super();
      /** @type {any} */
      this._data = null;
      this._animated = true;
      this._respectMotionPreference = true;
      this._willChange = false;
      /** @type {number | ((oldVal: number, newVal: number) => number)} */
      this.trend = (oldVal, newVal) => Math.sign(newVal - oldVal);
      this.transformTiming = { duration: 280, easing: DEFAULT_SPRING };
      /** @type {{ duration: number, easing?: string } | undefined} */
      this.spinTiming = undefined;
      this.opacityTiming = { duration: 140, easing: "ease-out" };
      /** @type {ShadowRoot | null} */
      this._sr = null;
      /** @type {Record<string, HTMLSpanElement>} */
      this._secs = {};
      /** @type {Map<string, NFEntry>} */
      this._entries = new Map();
      /** @type {Animation[]} */
      this._curtainAnims = [];
      this._animGen = 0;
      this._animating = false;
      /** @type {ReturnType<typeof setTimeout> | null} */
      this._settleTimer = null;
      this._created = false;
      /** @type {HTMLSpanElement | null} */
      this._root = null;
      /** @type {HTMLSpanElement | null} */
      this._clipEl = null;
      /** @type {HTMLSpanElement | null} */
      this._numEl = null;
    }

    get animated() { return this._animated; }
    set animated(v) {
      const next = !!v;
      if (this._animated !== next) {
        this._animated = next;
        if (!next) this._finishAllAnims();
      }
    }

    get respectMotionPreference() { return this._respectMotionPreference; }
    set respectMotionPreference(v) { this._respectMotionPreference = !!v; }

    get willChange() { return this._willChange; }
    set willChange(v) {
      this._willChange = !!v;
      if (this._willChange) this.setAttribute("data-will-change", "");
      else this.removeAttribute("data-will-change");
    }

    get data() { return this._data; }
    set data(nextData) {
      if (!nextData || nextData === this._data) return;
      if (!this._created) {
        this._mount(nextData);
        return;
      }
      this._update(nextData);
    }

    _isWarm() {
      return !!(this._willChange && !(this._respectMotionPreference && REDUCED_MQ && REDUCED_MQ.matches));
    }

    _canAnimate() {
      if (!this._animated) return false;
      if (this._respectMotionPreference && REDUCED_MQ && REDUCED_MQ.matches) return false;
      if (this.ownerDocument && this.ownerDocument.visibilityState !== "visible") return false;
      return this.offsetWidth > 0 && this.offsetHeight > 0;
    }

    /** @param {any} data */
    _mount(data) {
      this._data = data;
      this._sr = this.attachShadow({ mode: "closed" });
      const style = document.createElement("style");
      style.textContent = SHADOW_CSS;
      this._sr.appendChild(style);

      const root = document.createElement("span");
      root.className = "nf-root";
      root.setAttribute("role", "img");
      root.setAttribute("aria-label", String(data.valueAsString || ""));
      this._root = root;

      const pre = this._makeSec("nf-pre", "left");
      const clip = document.createElement("span");
      clip.className = "nf-clip";
      const num = this._makeSec("nf-num", "number");
      const intSec = this._makeSec("nf-int", "integer");
      const fracSec = this._makeSec("nf-frac", "fraction");
      const post = this._makeSec("nf-post", "right");
      num.appendChild(intSec);
      num.appendChild(fracSec);
      clip.appendChild(num);
      root.appendChild(pre);
      root.appendChild(clip);
      root.appendChild(post);
      this._sr.appendChild(root);

      this._secs = { pre, integer: intSec, fraction: fracSec, post };
      this._clipEl = clip;
      this._numEl = num;
      this._fillSection("pre", data.pre || []);
      this._fillSection("integer", data.integer || []);
      this._fillSection("fraction", data.fraction || []);
      this._fillSection("post", data.post || []);
      this._created = true;
    }

    /**
     * @param {string} cls
     * @param {string} part
     */
    _makeSec(cls, part) {
      const s = document.createElement("span");
      s.className = `nf-sec ${cls}`;
      s.setAttribute("part", part);
      return s;
    }

    /**
     * @param {string} secName
     * @param {NFPart} part
     * @returns {NFEntry}
     */
    _createEntry(secName, part) {
      const isDigit = part.type === "integer" || part.type === "fraction";
      const el = document.createElement("span");
      const strVal = String(part.value);
      /** @type {HTMLSpanElement | null} */
      let strip = null;
      /** @type {HTMLSpanElement | null} */
      let sizer = null;
      const warm = isDigit && this._isWarm();
      if (isDigit) {
        el.className = warm ? "nf-item nf-digit is-spinning" : "nf-item nf-digit";
        el.setAttribute("part", `digit ${part.type}-digit`);
        sizer = document.createElement("span");
        sizer.className = "nf-sizer";
        sizer.textContent = strVal;
        const reel = document.createElement("span");
        reel.className = "nf-reel";
        reel.setAttribute("aria-hidden", "true");
        strip = document.createElement("span");
        strip.className = "nf-strip";
        strip.textContent = warm ? STRIP_21 : strVal;
        if (warm) strip.style.transform = `translate3d(0,${(-Number(part.value) * STEP_EM).toFixed(4)}em,0)`;
        reel.appendChild(strip);
        el.appendChild(sizer);
        el.appendChild(reel);
      } else {
        el.className = "nf-item nf-sym";
        el.setAttribute("part", `symbol ${part.type}`);
        el.textContent = strVal;
      }
      return {
        el,
        isDigit,
        strip,
        sizer,
        value: isDigit ? Number(part.value) : strVal,
        key: `${secName}|${part.key}`,
        sec: secName,
        exiting: false,
        spinning: warm,
        flipAnim: null,
        spinAnim: null,
      };
    }

    /**
     * @param {string} secName
     * @param {NFPart[]} parts
     */
    _fillSection(secName, parts) {
      const secEl = this._secs[secName];
      for (let i = 0; i < parts.length; i++) {
        const entry = this._createEntry(secName, parts[i]);
        this._entries.set(entry.key, entry);
        secEl.appendChild(entry.el);
      }
    }

    /** @param {boolean} [keepClass] */
    _clearCurtain(keepClass) {
      for (let i = 0; i < this._curtainAnims.length; i++) cancelAnim(this._curtainAnims[i]);
      this._curtainAnims.length = 0;
      if (!keepClass && this._clipEl) {
        this._clipEl.classList.remove("is-curtain");
        this._clipEl.style.removeProperty("--nf-clip-r");
      }
    }

    _cancelSettle() {
      if (this._settleTimer !== null) {
        clearTimeout(this._settleTimer);
        this._settleTimer = null;
      }
    }

    _settleSpins() {
      const keepWarm = this._isWarm();
      this._entries.forEach((entry) => {
        if (!entry.exiting && entry.spinning && entry.strip) {
          if (keepWarm) {
            entry.strip.style.transform = `translate3d(0,${(-Number(entry.value) * STEP_EM).toFixed(4)}em,0)`;
          } else {
            entry.spinning = false;
            entry.el.classList.remove("is-spinning");
            entry.strip.textContent = String(entry.value);
            entry.strip.style.transform = "";
          }
        }
      });
    }

    _scheduleSettle() {
      this._cancelSettle();
      this._settleTimer = setTimeout(() => {
        this._settleTimer = null;
        if (!this._animating) this._settleSpins();
      }, 120);
    }

    _finishAllAnims() {
      this._cancelSettle();
      this._clearCurtain();
      if (!this._sr) return;
      const anims = typeof this._sr.getAnimations === "function" ? this._sr.getAnimations() : [];
      for (let i = 0; i < anims.length; i++) {
        try { anims[i].finish(); } catch {}
      }
      this._animating = false;
      this._cleanupAfterAnims(false);
    }

    /** @param {boolean} [keepSpins] */
    _cleanupAfterAnims(keepSpins) {
      this._clearCurtain();
      const keepWarm = this._isWarm();
      /** @type {string[]} */
      const toDelete = [];
      this._entries.forEach((entry, k) => {
        entry.flipAnim = null;
        entry.spinAnim = null;
        if (entry.exiting) {
          if (entry.el.parentNode) entry.el.parentNode.removeChild(entry.el);
          toDelete.push(k);
        } else if (!keepSpins && entry.spinning && entry.strip) {
          if (keepWarm) {
            entry.strip.style.transform = `translate3d(0,${(-Number(entry.value) * STEP_EM).toFixed(4)}em,0)`;
          } else {
            entry.spinning = false;
            entry.el.classList.remove("is-spinning");
            entry.strip.textContent = String(entry.value);
            entry.strip.style.transform = "";
          }
        }
      });
      for (let i = 0; i < toDelete.length; i++) this._entries.delete(toDelete[i]);
    }

    /** @param {any} nextData */
    _update(nextData) {
      this._cancelSettle();
      const prevData = this._data;
      this._data = nextData;
      if (this._root) this._root.setAttribute("aria-label", String(nextData.valueAsString || ""));

      const animate = this._canAnimate();
      const trend = typeof this.trend === "function"
        ? this.trend(Number(prevData.value || 0), Number(nextData.value || 0))
        : Number(this.trend || 0);

      /** @type {Array<{ sec: string, parts: NFPart[] }>} */
      const secList = [
        { sec: "pre", parts: nextData.pre || [] },
        { sec: "integer", parts: nextData.integer || [] },
        { sec: "fraction", parts: nextData.fraction || [] },
        { sec: "post", parts: nextData.post || [] },
      ];

      /** @type {Set<string>} */
      const nextKeys = new Set();
      for (let s0 = 0; s0 < secList.length; s0++) {
        const sp = secList[s0];
        for (let p0 = 0; p0 < sp.parts.length; p0++) {
          nextKeys.add(`${sp.sec}|${sp.parts[p0].key}`);
        }
      }

      // 1. READ BEFORE
      /** @type {Map<string, { left: number, top?: number, width?: number, localLeft?: number, localRight?: number, localTop?: number }>} */
      const beforePos = new Map();
      /** @type {Map<string, number>} */
      const beforeSpinIdx = new Map();
      let prevClipLeft = 0;
      /** @type {DOMRect | null} */
      let oldIntR = null;
      /** @type {DOMRect | null} */
      let oldNumR = null;
      let oldFracW = 0;
      let oldFsStr = "";
      if (animate) {
        if (this._clipEl) prevClipLeft = this._clipEl.getBoundingClientRect().left;
        if (this._secs.integer) oldIntR = this._secs.integer.getBoundingClientRect();
        if (this._numEl) oldNumR = this._numEl.getBoundingClientRect();
        if (this._secs.fraction) oldFracW = this._secs.fraction.offsetWidth;
        oldFsStr = getComputedStyle(this).fontSize;
        const selfSecs = this._secs;
        let stepPx = 0;
        this._entries.forEach((entry, k) => {
          if (entry.exiting) return;
          const r = entry.el.getBoundingClientRect();
          if (!nextKeys.has(k)) {
            const parentW = selfSecs[entry.sec] ? selfSecs[entry.sec].offsetWidth : 0;
            beforePos.set(k, {
              left: r.left,
              top: r.top,
              width: r.width,
              localLeft: entry.el.offsetLeft,
              localRight: Math.max(0, parentW - entry.el.offsetLeft - entry.el.offsetWidth),
              localTop: entry.el.offsetTop,
            });
          } else {
            beforePos.set(k, { left: r.left });
          }
          if (entry.spinning && entry.strip) {
            if (!stepPx) {
              const fs = parseFloat(getComputedStyle(entry.strip).fontSize) || 14;
              stepPx = fs * STEP_EM;
            }
            if (stepPx > 0) beforeSpinIdx.set(k, -readTranslateYPx(entry.strip) / stepPx);
          }
        });
      }

      // 2. WRITE DOM
      if (typeof nextData._beforeMutate === "function") nextData._beforeMutate();
      if (animate) this._clearCurtain(true);

      /** @type {NFEntry[]} */
      const exitingNow = [];
      /** @type {NFEntry[]} */
      const enteringNow = [];
      /** @type {Array<{ entry: NFEntry, fromIdx: number, toIdx: number }>} */
      const spinningNow = [];
      /** @type {Animation[]} */
      const carryAnims = [];
      /** @type {NFEntry[]} */
      const symbolChanged = [];
      /** @type {NFEntry[]} */
      const liveEntries = [];

      /** @type {string[]} */
      const toDropSync = [];
      this._entries.forEach((entry, k) => {
        if (!nextKeys.has(k)) {
          if (!animate) {
            cancelAnim(entry.flipAnim);
            cancelAnim(entry.spinAnim);
            if (entry.el.parentNode) entry.el.parentNode.removeChild(entry.el);
            toDropSync.push(k);
          } else if (!entry.exiting) {
            const bp = beforePos.get(k);
            cancelAnim(entry.flipAnim);
            entry.flipAnim = null;
            entry.exiting = true;
            entry.el.classList.add("nf-exit");
            if (bp) {
              if (entry.sec === "integer" || entry.sec === "pre") {
                entry.el.style.left = "";
                entry.el.style.right = `${bp.localRight}px`;
              } else {
                entry.el.style.right = "";
                entry.el.style.left = `${bp.localLeft}px`;
              }
              entry.el.style.top = `${bp.localTop}px`;
              if (oldFsStr) entry.el.style.fontSize = oldFsStr;
            }
            exitingNow.push(entry);
          }
        }
      });
      for (let td = 0; td < toDropSync.length; td++) this._entries.delete(toDropSync[td]);

      for (let si = 0; si < secList.length; si++) {
        const secObj = secList[si];
        const secEl = this._secs[secObj.sec];
        const parts = secObj.parts;
        /** @type {ChildNode | null} */
        let cursor = secEl.firstChild;
        while (cursor && cursor.nodeType === 1 && /** @type {Element} */ (cursor).classList.contains("nf-exit")) {
          cursor = cursor.nextSibling;
        }
        for (let pi = 0; pi < parts.length; pi++) {
          const part = parts[pi];
          const key = `${secObj.sec}|${part.key}`;
          let entry = this._entries.get(key);
          if (!entry) {
            entry = this._createEntry(secObj.sec, part);
            this._entries.set(key, entry);
            secEl.insertBefore(entry.el, cursor);
            enteringNow.push(entry);
          } else {
            if (animate && entry.flipAnim) {
              cancelAnim(entry.flipAnim);
              entry.flipAnim = null;
            }
            if (entry.exiting) {
              entry.exiting = false;
              entry.el.classList.remove("nf-exit");
              entry.el.style.left = "";
              entry.el.style.right = "";
              entry.el.style.top = "";
              cancelAnim(entry.spinAnim);
              entry.spinAnim = null;
              if (typeof entry.el.getAnimations === "function") {
                entry.el.getAnimations().forEach((a) => a.cancel());
              }
              enteringNow.push(entry);
            }
            if (entry.el === cursor) {
              cursor = cursor.nextSibling;
              while (cursor && cursor.nodeType === 1 && /** @type {Element} */ (cursor).classList.contains("nf-exit")) {
                cursor = cursor.nextSibling;
              }
            } else {
              secEl.insertBefore(entry.el, cursor);
            }
            if (entry.isDigit && entry.strip) {
              const nextNum = Number(part.value);
              const prevNum = Number(entry.value);
              if (nextNum !== prevNum) {
                entry.value = nextNum;
                if (entry.sizer) entry.sizer.textContent = String(nextNum);
                if (animate) {
                  const startVal = beforeSpinIdx.has(key) ? /** @type {number} */ (beforeSpinIdx.get(key)) : prevNum;
                  const range = calcSpinRange(startVal, nextNum, trend);
                  cancelAnim(entry.spinAnim);
                  entry.spinAnim = null;
                  if (range) {
                    if (!entry.spinning) {
                      entry.spinning = true;
                      entry.el.classList.add("is-spinning");
                      entry.strip.textContent = STRIP_21;
                    }
                    entry.strip.style.transform = `translate3d(0,${-range.toIdx * STEP_EM}em,0)`;
                    spinningNow.push({ entry, fromIdx: range.fromIdx, toIdx: range.toIdx });
                  }
                } else {
                  cancelAnim(entry.spinAnim);
                  entry.spinAnim = null;
                  if (this._isWarm() && entry.spinning) {
                    entry.strip.style.transform = `translate3d(0,${(-nextNum * STEP_EM).toFixed(4)}em,0)`;
                  } else {
                    entry.spinning = false;
                    entry.el.classList.remove("is-spinning");
                    entry.strip.textContent = String(nextNum);
                    entry.strip.style.transform = "";
                  }
                }
              } else if (animate && entry.spinAnim && entry.spinAnim.playState === "running") {
                carryAnims.push(entry.spinAnim);
              }
            } else {
              const nextStr = String(part.value);
              if (entry.value !== nextStr) {
                entry.value = nextStr;
                entry.el.textContent = nextStr;
                if (animate) symbolChanged.push(entry);
              }
            }
          }
          liveEntries.push(entry);
        }
      }

      if (!animate) {
        this._finishAllAnims();
        return;
      }

      // 3. READ AFTER
      const newIntR = this._secs.integer ? this._secs.integer.getBoundingClientRect() : null;
      const newNumR = this._numEl ? this._numEl.getBoundingClientRect() : null;
      const newFracW = this._secs.fraction ? this._secs.fraction.offsetWidth : 0;
      const newFs = parseFloat(getComputedStyle(this).fontSize) || 14;
      const leftDx = oldIntR && newIntR ? oldIntR.left - newIntR.left : 0;
      const midDx = oldIntR && newIntR ? oldIntR.right - newIntR.right : 0;
      const rightDx = oldNumR && newNumR ? oldNumR.right - newNumR.right : 0;

      /** @type {Array<{ entry: NFEntry, dx: number }>} */
      const flips = [];
      for (let li = 0; li < liveEntries.length; li++) {
        const le = liveEntries[li];
        const prev = beforePos.get(le.key);
        if (!prev) continue;
        const nr = le.el.getBoundingClientRect();
        const dx = prev.left - nr.left;
        if (Math.abs(dx) >= 0.5) flips.push({ entry: le, dx });
      }
      const rigidLeadDx = Math.min(Math.abs(leftDx) * 0.35, newFs * 0.65);
      /** @type {Array<{ entry: NFEntry, dx: number }>} */
      const enterPlans = [];
      for (let epi = 0; epi < enteringNow.length; epi++) {
        const eItem = enteringNow[epi];
        const eR = eItem.el.getBoundingClientRect();
        let eDx = 0;
        if (eItem.sec === "pre") {
          eDx = Math.abs(leftDx) >= 1 ? leftDx : Math.min(eR.width || newFs * 0.5, newFs * 0.55);
        } else if (eItem.sec === "integer") {
          if (Math.abs(midDx) >= 1) eDx = midDx;
          else if (oldIntR && leftDx > 2 && eR.right <= oldIntR.left + 2) eDx = rigidLeadDx;
        } else if (eItem.sec === "fraction") {
          eDx = Math.abs(midDx) >= 1 ? midDx : -Math.min(eR.width || newFs * 0.4, newFs * 0.45);
        } else if (eItem.sec === "post") {
          const pDx = oldFracW > 0 ? rightDx : midDx;
          eDx = Math.abs(pDx) >= 1 ? pDx : -Math.min(eR.width || newFs * 0.5, newFs * 0.55);
        }
        enterPlans.push({ entry: eItem, dx: eDx });
      }
      /** @type {Array<{ entry: NFEntry, fromDx: number, fromDy: number, travelDx: number }>} */
      const exitPlans = [];
      for (let xpi = 0; xpi < exitingNow.length; xpi++) {
        const xItem = exitingNow[xpi];
        const xBp = beforePos.get(xItem.key);
        const xCur = xItem.el.getBoundingClientRect();
        const fDx = xBp ? xBp.left - xCur.left : 0;
        const fDy = xBp && xBp.top != null ? xBp.top - xCur.top : 0;
        let tDx = 0;
        if (xItem.sec === "pre") {
          tDx = Math.abs(leftDx) >= 1 ? -leftDx : Math.min((xBp && xBp.width) || newFs * 0.5, newFs * 0.55);
        } else if (xItem.sec === "integer") {
          if (Math.abs(midDx) >= 1) tDx = -midDx;
          else if (newIntR && leftDx < -2 && xBp && xBp.left < newIntR.left) tDx = rigidLeadDx;
        } else if (xItem.sec === "fraction") {
          tDx = -midDx;
        } else if (xItem.sec === "post") {
          const epDx = newFracW > 0 ? -rightDx : -midDx;
          tDx = Math.abs(epDx) >= 1 ? epDx : -Math.min((xBp && xBp.width) || newFs * 0.5, newFs * 0.55);
        }
        exitPlans.push({ entry: xItem, fromDx: fDx, fromDy: fDy, travelDx: tDx });
      }
      const growLeft = this._clipEl && prevClipLeft ? prevClipLeft - this._clipEl.getBoundingClientRect().left : 0;

      const hasPre = !!(nextData.pre && nextData.pre.length);
      const sideMaskLeft = !!(hasPre && this._clipEl && Math.abs(midDx) >= 2);
      const wantCurtain = !!(hasPre && this._clipEl && this._numEl && growLeft > 1 && !sideMaskLeft);
      if (this._clipEl) {
        const needClip = wantCurtain || sideMaskLeft;
        this._clipEl.classList.toggle("is-curtain", needClip);
        if (sideMaskLeft) this._clipEl.style.setProperty("--nf-clip-r", `${Math.ceil(Math.abs(midDx)) + 24}px`);
        else this._clipEl.style.removeProperty("--nf-clip-r");
      }
      if (!flips.length && !spinningNow.length && !enteringNow.length && !exitingNow.length && !symbolChanged.length && !wantCurtain) {
        if (!this._animating) this._scheduleSettle();
        return;
      }

      // 4. ANIMATE (100% GPU compositor: translate3d + opacity, composite: 'replace')
      const tCfg = this.transformTiming || { duration: 280, easing: DEFAULT_SPRING };
      const sCfg = this.spinTiming || tCfg;
      const oCfg = this.opacityTiming || { duration: Math.round((tCfg.duration || 280) * 0.5), easing: "ease-out" };

      const moveTiming = {
        duration: tCfg.duration || 280,
        easing: safeEasing(tCfg.easing),
        composite: /** @type {CompositeOperation} */ ("replace"),
      };
      const spinTiming = {
        duration: sCfg.duration || tCfg.duration || 280,
        easing: safeEasing(sCfg.easing || tCfg.easing),
        composite: /** @type {CompositeOperation} */ ("replace"),
      };
      const opInTiming = {
        duration: oCfg.duration || 140,
        easing: safeEasing(oCfg.easing || "ease-out"),
        composite: /** @type {CompositeOperation} */ ("replace"),
      };
      const opOutTiming = {
        duration: Math.max(65, Math.round((tCfg.duration || 280) * 0.42)),
        easing: safeEasing(oCfg.easing || "ease-out"),
        fill: /** @type {FillMode} */ ("forwards"),
        composite: /** @type {CompositeOperation} */ ("replace"),
      };
      const moveOutTiming = {
        duration: moveTiming.duration,
        easing: moveTiming.easing,
        fill: /** @type {FillMode} */ ("forwards"),
        composite: /** @type {CompositeOperation} */ ("replace"),
      };

      /** @type {Animation[]} */
      const anims = carryAnims.slice();
      if (wantCurtain && this._clipEl && this._numEl) {
        const gx = growLeft.toFixed(2);
        const cAnim = this._clipEl.animate(
          [{ transform: `translate3d(${gx}px,0,0)` }, { transform: "translate3d(0,0,0)" }],
          moveTiming
        );
        const nAnim = this._numEl.animate(
          [{ transform: `translate3d(-${gx}px,0,0)` }, { transform: "translate3d(0,0,0)" }],
          moveTiming
        );
        this._curtainAnims.push(cAnim, nAnim);
        anims.push(cAnim, nAnim);
      }
      for (let fi = 0; fi < flips.length; fi++) {
        const f = flips[fi];
        const fAnim = f.entry.el.animate(
          [{ transform: `translate3d(${f.dx.toFixed(2)}px,0,0)` }, { transform: "translate3d(0,0,0)" }],
          moveTiming
        );
        f.entry.flipAnim = fAnim;
        anims.push(fAnim);
      }
      for (let spI = 0; spI < spinningNow.length; spI++) {
        const spItem = spinningNow[spI];
        if (spItem.entry.strip) {
          const sAnim = spItem.entry.strip.animate(
            [
              { transform: `translate3d(0,${(-spItem.fromIdx * STEP_EM).toFixed(4)}em,0)` },
              { transform: `translate3d(0,${(-spItem.toIdx * STEP_EM).toFixed(4)}em,0)` },
            ],
            spinTiming
          );
          spItem.entry.spinAnim = sAnim;
          anims.push(sAnim);
        }
      }
      const enterDelta = (trend || 1) > 0 ? 0.38 : -0.38;
      const opInFast = {
        duration: Math.max(65, Math.round((tCfg.duration || 280) * 0.48)),
        easing: safeEasing(oCfg.easing || "ease-out"),
        composite: /** @type {CompositeOperation} */ ("replace"),
      };
      for (let ei = 0; ei < enterPlans.length; ei++) {
        const ep = enterPlans[ei];
        const ent = ep.entry;
        anims.push(ent.el.animate([{ opacity: 0 }, { opacity: 1 }], opInFast));
        if (Math.abs(ep.dx) >= 0.5) {
          const eFlip = ent.el.animate(
            [{ transform: `translate3d(${ep.dx.toFixed(2)}px,0,0)` }, { transform: "translate3d(0,0,0)" }],
            moveTiming
          );
          ent.flipAnim = eFlip;
          anims.push(eFlip);
        }
        if (ent.isDigit && ent.strip && !ent.spinAnim && Math.abs(ep.dx) < 6) {
          const baseEm = ent.spinning ? -Number(ent.value) * STEP_EM : 0;
          const eSlide = ent.strip.animate(
            [
              { transform: `translate3d(0,${(baseEm + enterDelta).toFixed(4)}em,0)` },
              { transform: `translate3d(0,${baseEm.toFixed(4)}em,0)` },
            ],
            moveTiming
          );
          ent.spinAnim = eSlide;
          anims.push(eSlide);
        }
      }
      const exitY = (trend || 1) > 0 ? -0.38 * newFs : 0.38 * newFs;
      for (let xi = 0; xi < exitPlans.length; xi++) {
        const xp = exitPlans[xi];
        const ex = xp.entry;
        anims.push(ex.el.animate([{ opacity: 1 }, { opacity: 0 }], opOutTiming));
        const eDy = ex.isDigit && Math.abs(xp.travelDx) < 6 ? exitY : 0;
        if (Math.abs(xp.fromDx) >= 0.5 || Math.abs(xp.fromDy) >= 0.5 || Math.abs(xp.travelDx) >= 0.5 || Math.abs(eDy) >= 0.5) {
          anims.push(ex.el.animate(
            [
              { transform: `translate3d(${xp.fromDx.toFixed(2)}px,${xp.fromDy.toFixed(2)}px,0)` },
              { transform: `translate3d(${(xp.fromDx + xp.travelDx).toFixed(2)}px,${(xp.fromDy + eDy).toFixed(2)}px,0)` },
            ],
            moveOutTiming
          ));
        }
      }
      for (let sci = 0; sci < symbolChanged.length; sci++) {
        anims.push(symbolChanged[sci].el.animate([{ opacity: 0.25 }, { opacity: 1 }], opInTiming));
      }

      const gen = ++this._animGen;
      if (!this._animating) {
        this._animating = true;
        this.dispatchEvent(new Event("animationsstart"));
      }
      Promise.all(anims.map((a) => a.finished.catch(() => {}))).then(() => {
        if (gen !== this._animGen) return;
        this._animating = false;
        this._cleanupAfterAnims(true);
        this._scheduleSettle();
        this.dispatchEvent(new Event("animationsfinish"));
      });
    }
  }

  customElements.define("number-flow", NumberFlowElement);
})();

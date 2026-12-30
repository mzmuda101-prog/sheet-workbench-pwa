// @ts-check
// formula-backend.js — cienki, niezależny od silnika adapter asynchronicznego backendu formuł.
//
// Cała aplikacja (formula-calc.js, UI, zapis .xlsx) rozmawia WYŁĄCZNIE przez ten wąski kontrakt:
//   loadWorkbook(snapshot) -> Promise<void>
//   setCell(sheet, row, col, cellSpec) -> Promise<void>
//   setCells(updates) -> Promise<void>
//   setRowHidden(sheet, row, hidden) -> Promise<void>
//   evaluate(version) -> Promise<{ version: number, stale?: boolean, results: any[] } | null>
//   isActive() -> boolean
//   dispose() -> void   (bezwarunkowo ubija Web Workera: worker.terminate())
//
// Środek Workera (dziś ironcalc_base v0.9.1 w app/formula-wasm-worker.js) można w przyszłości
// podmienić np. na IronCalc 1.0 z grafem zależności albo Formualizer bez przerabiania reszty apki.

(function (global) {
  "use strict";

  const te = new TextEncoder();

  class BatchEncoder {
    constructor(cap = 32768) {
      this.buf = new Uint8Array(cap);
      this.dv = new DataView(this.buf.buffer);
      this.pos = 0;
    }
    ensure(extra) {
      if (this.pos + extra <= this.buf.length) return;
      let cap = this.buf.length * 2;
      while (cap < this.pos + extra) cap *= 2;
      const next = new Uint8Array(cap);
      next.set(this.buf.subarray(0, this.pos));
      this.buf = next;
      this.dv = new DataView(this.buf.buffer);
    }
    _hdr(tag, sheet, row0, col0) {
      this.buf[this.pos++] = tag;
      this.dv.setUint16(this.pos, sheet, true); this.pos += 2;
      this.dv.setInt32(this.pos, row0 + 1, true); this.pos += 4;
      this.dv.setInt32(this.pos, col0 + 1, true); this.pos += 4;
    }
    addCell(sheet, row0, col0, kind, value) {
      if (row0 < 0 || col0 < 0 || row0 >= 1048576 || col0 >= 16384) return;
      if (kind === "z") {
        this.ensure(11);
        this._hdr(6, sheet, row0, col0);
        return;
      }
      if (kind === "n") {
        if (typeof value !== "number" || !Number.isFinite(value)) return;
        this.ensure(19);
        this._hdr(1, sheet, row0, col0);
        this.dv.setFloat64(this.pos, value, true); this.pos += 8;
        return;
      }
      if (kind === "b") {
        this.ensure(12);
        this._hdr(3, sheet, row0, col0);
        this.buf[this.pos++] = value ? 1 : 0;
        return;
      }
      if (kind === "s" || kind === "f" || kind === "e") {
        let str = String(value ?? "");
        if (kind === "f" && !str.startsWith("=")) str = "=" + str;
        const b = te.encode(str);
        this.ensure(15 + b.length);
        this._hdr(kind === "s" ? 2 : kind === "f" ? 4 : 7, sheet, row0, col0);
        this.dv.setUint32(this.pos, b.length, true); this.pos += 4;
        this.buf.set(b, this.pos); this.pos += b.length;
      }
    }
    addDenseNumericRow(sheet, row0, col0Start, values) {
      const n = values.length;
      if (!n || row0 < 0 || col0Start < 0) return;
      this.ensure(15 + n * 8);
      this._hdr(8, sheet, row0, col0Start);
      this.dv.setUint32(this.pos, n, true); this.pos += 4;
      for (let i = 0; i < n; i++) {
        this.dv.setFloat64(this.pos, values[i], true);
        this.pos += 8;
      }
    }
    addRowHidden(sheet, row0, hidden) {
      if (row0 < 0 || row0 >= 1048576) return;
      this.ensure(12);
      this._hdr(9, sheet, row0, 0);
      this.buf[this.pos++] = hidden ? 1 : 0;
    }
    finish() {
      return this.buf.slice(0, this.pos);
    }
  }

  function workerUrl() {
    const g = /** @type {any} */ (global);
    // `const` z core.js nie trafia na window, więc najpierw czytamy samą zmienną
    const v = typeof APP_BUILD_VERSION === "string" && APP_BUILD_VERSION ? APP_BUILD_VERSION
      : (typeof g.APP_BUILD_VERSION === "string" && g.APP_BUILD_VERSION ? g.APP_BUILD_VERSION : "");
    return v ? `app/formula-wasm-worker.js?v=${encodeURIComponent(v)}` : "app/formula-wasm-worker.js";
  }

  function create() {
    /** @type {Worker|null} */
    let worker = null;
    let epoch = 0;
    let reqSeq = 0;
    let latestEvalSeq = 0;
    let spawns = 0;
    let terminates = 0;
    /** @type {Map<number, { epoch: number, resolve: (v:any)=>void, reject: (e:Error)=>void }>} */
    const pending = new Map();

    function rejectAll(reason) {
      for (const [, p] of pending) p.reject(new Error(reason));
      pending.clear();
    }

    function dispose() {
      epoch++;
      latestEvalSeq = 0;
      if (worker) {
        try { worker.terminate(); } catch { /* już ubity */ }
        worker = null;
        terminates++;
      }
      rejectAll("disposed");
    }

    function ensureWorker() {
      if (worker) return worker;
      if (typeof Worker !== "function") throw new Error("Web Worker niedostępny");
      const w = new Worker(workerUrl());
      spawns++;
      worker = w;
      w.onmessage = (e) => {
        const d = e.data || {};
        const p = pending.get(d.id);
        if (!p) return;
        pending.delete(d.id);
        if (d.epoch !== epoch) {
          p.resolve({ stale: true, version: d.version, results: [] });
          return;
        }
        if (!d.ok) {
          p.reject(new Error(d.error || "Błąd silnika formuł WASM"));
          return;
        }
        if (d.op === "evaluate") {
          if (d.id < latestEvalSeq) {
            p.resolve({ stale: true, version: d.version, results: [] });
          } else {
            p.resolve({ stale: false, version: d.version, results: d.results || [] });
          }
          return;
        }
        p.resolve(d.warnings && d.warnings.length ? { warnings: d.warnings } : undefined);
      };
      w.onerror = (ev) => {
        const msg = ev && ev.message ? ev.message : "Błąd krytyczny Web Workera formuł";
        if (worker === w) {
          try { w.terminate(); } catch { /* ignore */ }
          worker = null;
          terminates++;
          epoch++;
        }
        rejectAll(msg);
      };
      return w;
    }

    function post(msg, transfer) {
      const w = ensureWorker();
      const id = ++reqSeq;
      const curEpoch = epoch;
      return new Promise((resolve, reject) => {
        pending.set(id, { epoch: curEpoch, resolve, reject });
        const payload = { ...msg, id, epoch: curEpoch };
        if (transfer && transfer.length) w.postMessage(payload, transfer);
        else w.postMessage(payload);
      });
    }

    /**
     * Ładuje migawkę skoroszytu do Workera (tylko wartości z wybranych kolumn + formuły + nazwy + ukryte wiersze).
     * @param {{ sheets: string[], names?: Array<{ name: string, formula: string, scope: number }>, cells?: Array<{ sheet: number, row: number, col: number, kind: string, value?: any }>, denseNumericRows?: Array<{ sheet: number, row: number, colStart: number, values: number[] }>, hiddenRows?: Array<{ sheet: number, row: number, hidden: boolean }>, tz?: string, locale?: string }} snapshot
     */
    function loadWorkbook(snapshot) {
      const enc = new BatchEncoder(65536);
      if (Array.isArray(snapshot.denseNumericRows)) {
        for (const r of snapshot.denseNumericRows) {
          enc.addDenseNumericRow(r.sheet, r.row, r.colStart, r.values);
        }
      }
      if (Array.isArray(snapshot.cells)) {
        for (const c of snapshot.cells) {
          enc.addCell(c.sheet, c.row, c.col, c.kind, c.value);
        }
      }
      if (Array.isArray(snapshot.hiddenRows)) {
        for (const h of snapshot.hiddenRows) {
          enc.addRowHidden(h.sheet, h.row, !!h.hidden);
        }
      }
      const batch = enc.finish();
      const tz = snapshot.tz || (typeof Intl !== "undefined" ? Intl.DateTimeFormat().resolvedOptions().timeZone : "UTC") || "UTC";
      return post(
        { op: "loadWorkbook", sheets: snapshot.sheets || ["Sheet1"], names: snapshot.names || [], batch, tz, locale: snapshot.locale },
        batch.byteLength ? [batch.buffer] : undefined,
      );
    }

    /**
     * Aktualizuje pojedynczą komórkę w załadowanym modelu.
     * @param {number} sheet
     * @param {number} row
     * @param {number} col
     * @param {{ kind: string, value?: any }} spec
     */
    function setCell(sheet, row, col, spec) {
      return setCells([{ sheet, row, col, kind: spec.kind, value: spec.value }]);
    }

    /**
     * Aktualizuje paczkę komórek w załadowanym modelu jednym transferem binarnym.
     * @param {Array<{ sheet: number, row: number, col: number, kind: string, value?: any }>} updates
     */
    function setCells(updates) {
      if (!updates || !updates.length) return Promise.resolve();
      const enc = new BatchEncoder(Math.max(1024, updates.length * 32));
      for (const u of updates) enc.addCell(u.sheet, u.row, u.col, u.kind, u.value);
      const batch = enc.finish();
      return post({ op: "setCells", batch }, batch.byteLength ? [batch.buffer] : undefined);
    }

    /**
     * Oznacza wiersz jako ukryty/widoczny (SUBTOTAL).
     * @param {number} sheet
     * @param {number} row
     * @param {boolean} hidden
     */
    function setRowHidden(sheet, row, hidden) {
      return post({ op: "setRowHidden", sheet, row, hidden: !!hidden });
    }

    /**
     * Przelicza model; starsze w locie wyniki automatycznie wracają z `stale: true`.
     * @param {number} version
     */
    function evaluate(version) {
      const w = ensureWorker();
      const id = ++reqSeq;
      latestEvalSeq = id;
      const curEpoch = epoch;
      return new Promise((resolve, reject) => {
        pending.set(id, { epoch: curEpoch, resolve, reject });
        w.postMessage({ op: "evaluate", id, epoch: curEpoch, version });
      });
    }

    return {
      loadWorkbook,
      setCell,
      setCells,
      setRowHidden,
      evaluate,
      isActive: () => worker !== null,
      stats: () => ({ spawns, terminates, active: worker !== null }),
      dispose,
    };
  }

  global.SwbFormulaBackend = { create };
})(typeof window !== "undefined" ? window : globalThis);

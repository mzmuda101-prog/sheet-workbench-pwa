// @ts-check
// Dedykowany, leniwie uruchamiany Web Worker dla silnika formuł Rust/WASM (app/wasm/sheet-formula.wasm).
// Ładowany z tym samym ?v=... co precache Service Workera -> działa w pełni offline.
// Komunikuje się wyłącznie z adapterem app/formula-backend.js (wąski protokół niezależny od reszty apki).

(() => {
  "use strict";

  const td = new TextDecoder("utf-8");
  const te = new TextEncoder();

/** @type {Map<string, Intl.DateTimeFormat>} */
const tzFmtCache = new Map();
function getTzFormatter(tz) {
  let f = tzFmtCache.get(tz);
  if (!f) {
    f = new Intl.DateTimeFormat("en-US", {
      timeZone: tz,
      year: "numeric",
      month: "2-digit",
      day: "2-digit",
      hour: "2-digit",
      minute: "2-digit",
      second: "2-digit",
      hourCycle: "h23",
    });
    tzFmtCache.set(tz, f);
  }
  return f;
}

/**
 * Minimalne importy wymagane przez skompilowany ironcalc_base (tz, Date.now, Math.random, externref).
 * Dopasowanie po prefiksie uodparnia na zmianę hashy wasm-bindgen przy rekompilacji.
 * @param {WebAssembly.Module} mod
 * @param {{ exports: any }} holder
 */
function buildImports(mod, holder) {
  /** @type {any[]} */
  const heap = new Array(128).fill(undefined);
  heap.push(undefined, null, true, false);
  let nextIdx = heap.length;

  function addObj(obj) {
    if (nextIdx === heap.length) heap.push(heap.length + 1);
    const idx = nextIdx;
    nextIdx = heap[idx];
    heap[idx] = obj;
    return idx;
  }
  function dropObj(idx) {
    if (idx < 132) return;
    heap[idx] = nextIdx;
    nextIdx = idx;
  }
  function getStr(ptr, len) {
    return td.decode(new Uint8Array(holder.exports.memory.buffer, ptr, len));
  }

  /** @type {Record<string, Record<string, any>>} */
  const imports = {};
  for (const imp of WebAssembly.Module.imports(mod)) {
    if (!imports[imp.module]) imports[imp.module] = {};
    const n = imp.name;
    if (imp.module === "__wbindgen_externref_xform__") {
      if (n === "__wbindgen_externref_statics_end") {
        imports[imp.module][n] = () => 132;
      } else if (n === "__wbindgen_externref_table_grow") {
        imports[imp.module][n] = (delta) => {
          const old = heap.length;
          for (let i = 0; i < delta; i++) heap.push(undefined);
          return old;
        };
      } else if (n === "__wbindgen_externref_table_set_null") {
        imports[imp.module][n] = (idx) => { heap[idx] = undefined; };
      }
      continue;
    }

    if (n === "__wbindgen_object_drop_ref") {
      imports[imp.module][n] = (idx) => dropObj(idx);
    } else if (n.startsWith("__wbg_ic_tz_validate_")) {
      imports[imp.module][n] = (ptr, len) => {
        try { getTzFormatter(getStr(ptr, len)); return 1; } catch { return 0; }
      };
    } else if (n.startsWith("__wbg_ic_tz_all_")) {
      imports[imp.module][n] = () => {
        try {
          const s = new Set(Intl.supportedValuesOf("timeZone"));
          s.add("UTC");
          s.add("GMT");
          return addObj(Array.from(s));
        } catch {
          return addObj(["UTC", "GMT"]);
        }
      };
    } else if (n.startsWith("__wbg_ic_tz_parts_")) {
      imports[imp.module][n] = (ms, ptr, len) => {
        const tz = getStr(ptr, len);
        /** @type {Record<string, number>} */
        const p = {};
        for (const x of getTzFormatter(tz).formatToParts(new Date(ms))) {
          p[x.type] = parseInt(x.value, 10) || 0;
        }
        return addObj([p.year, p.month, p.day, p.hour, p.minute, p.second]);
      };
    } else if (n.startsWith("__wbg_get_unchecked_") || n.startsWith("__wbg_get_")) {
      imports[imp.module][n] = (idx, i) => addObj(heap[idx][i >>> 0]);
    } else if (n.startsWith("__wbg_length_")) {
      imports[imp.module][n] = (idx) => (heap[idx] ? heap[idx].length : 0);
    } else if (n.startsWith("__wbg_now_")) {
      imports[imp.module][n] = () => Date.now();
    } else if (n.startsWith("__wbg_random_")) {
      imports[imp.module][n] = () => Math.random();
    } else if (n.startsWith("__wbg___wbindgen_number_get_")) {
      imports[imp.module][n] = (retPtr, idx) => {
        const v = heap[idx];
        const dv = new DataView(holder.exports.memory.buffer);
        if (typeof v === "number") {
          dv.setInt32(retPtr, 1, true);
          dv.setFloat64(retPtr + 8, v, true);
        } else {
          dv.setInt32(retPtr, 0, true);
        }
      };
    } else if (n.startsWith("__wbg___wbindgen_string_get_")) {
      imports[imp.module][n] = (retPtr) => {
        const dv = new DataView(holder.exports.memory.buffer);
        dv.setInt32(retPtr, 0, true);
        dv.setInt32(retPtr + 4, 0, true);
      };
    } else if (n.startsWith("__wbg___wbindgen_throw_")) {
      imports[imp.module][n] = (ptr, len) => {
        throw new Error("formula wasm throw: " + getStr(ptr, len));
      };
    } else {
      imports[imp.module][n] = () => 0;
    }
  }
  return imports;
}

const formulaWasmUrl = "wasm/sheet-formula.wasm" + self.location.search;

/** @type {Promise<any>|null} */
let enginePromise = null;

function ensureEngine() {
  if (!enginePromise) {
    enginePromise = (async () => {
      const resp = await fetch(formulaWasmUrl);
      if (!resp.ok) throw new Error(`HTTP ${resp.status} (${formulaWasmUrl})`);
      const bytes = await resp.arrayBuffer();
      const mod = await WebAssembly.compile(bytes);
      /** @type {{ exports: any }} */
      const holder = { exports: null };
      const imports = buildImports(mod, holder);
      const inst = await WebAssembly.instantiate(mod, imports);
      holder.exports = inst.exports;
      const w = /** @type {any} */ (inst.exports);

      function writeInput(arr) {
        const ptr = w.sf_input_ptr(arr.byteLength);
        new Uint8Array(w.memory.buffer, ptr, arr.byteLength).set(arr);
        return arr.byteLength;
      }
      function writeStr(s) {
        return writeInput(te.encode(String(s)));
      }
      function readErr() {
        const len = w.sf_error_len();
        if (!len) return "Nieznany błąd WASM";
        return td.decode(new Uint8Array(w.memory.buffer, w.sf_error_ptr(), len));
      }
      function readOutStr() {
        const len = w.sf_output_len();
        if (!len) return "[]";
        return td.decode(new Uint8Array(w.memory.buffer, w.sf_output_ptr(), len));
      }
      function check(code, op) {
        if (code !== 1) throw new Error(`${op}: ${readErr()}`);
      }

      return {
        init(tz, locale) { // locale „pl”: przecinek w liczbach czytanych z tekstu i pisanych do tekstu; formuły zawsze po angielsku
          w.sf_reset();
          check(w.sf_init(writeStr(`${locale === "pl" ? "pl" : "en"}|${tz || "UTC"}|en`)), "init");
        },
        addSheet(name) {
          check(w.sf_add_sheet(writeStr(name)), "addSheet");
        },
        renameSheet(sheet, name) {
          check(w.sf_rename_sheet(sheet, writeStr(name)), "renameSheet");
        },
        defineName(name, formula, scope) {
          const clean = String(formula || "").replace(/^\s*=/, "");
          const rc = w.sf_define_name(scope, writeStr(`${name}\0${clean}`));
          if (rc !== 1) return readErr();
          return null;
        },
        setRowHidden(sheet, row1, hidden) {
          check(w.sf_set_row_hidden(sheet, row1, hidden ? 1 : 0), "setRowHidden");
        },
        loadBatch(bytes) {
          if (!bytes || !bytes.byteLength) return;
          check(w.sf_load_batch(writeInput(bytes)), "loadBatch");
        },
        evaluate() {
          check(w.sf_evaluate(), "evaluate");
          check(w.sf_get_results_json(), "getResults");
          return JSON.parse(readOutStr());
        },
      };
    })();
  }
  return enginePromise;
}

self.onmessage = async (event) => {
  const msg = event.data || {};
  const { id, epoch, op } = msg;
  try {
    const eng = await ensureEngine();
    if (op === "loadWorkbook") {
      eng.init(msg.tz || "UTC", msg.locale);
      const sheets = Array.isArray(msg.sheets) && msg.sheets.length ? msg.sheets : ["Sheet1"];
      if (sheets[0] !== "Sheet1") {
        try { eng.renameSheet(0, sheets[0]); } catch { /* np. inna wielkość liter */ }
      }
      for (let i = 1; i < sheets.length; i++) {
        eng.addSheet(sheets[i]);
      }
      const warnings = [];
      if (Array.isArray(msg.names)) {
        for (const nm of msg.names) {
          if (nm && nm.name && nm.formula) {
            const err = eng.defineName(nm.name, nm.formula, Number.isInteger(nm.scope) ? nm.scope : -1);
            if (err) warnings.push(`defineName(${nm.name}): ${err}`);
          }
        }
      }
      if (msg.batch && msg.batch.byteLength) {
        eng.loadBatch(msg.batch instanceof Uint8Array ? msg.batch : new Uint8Array(msg.batch));
      }
      self.postMessage({ id, epoch, op, ok: true, warnings });
      return;
    }
    if (op === "setCells") {
      if (msg.batch && msg.batch.byteLength) {
        eng.loadBatch(msg.batch instanceof Uint8Array ? msg.batch : new Uint8Array(msg.batch));
      }
      self.postMessage({ id, epoch, op, ok: true });
      return;
    }
    if (op === "setRowHidden") {
      eng.setRowHidden(msg.sheet >>> 0, (msg.row | 0) + 1, !!msg.hidden);
      self.postMessage({ id, epoch, op, ok: true });
      return;
    }
    if (op === "evaluate") {
      const results = eng.evaluate();
      self.postMessage({ id, epoch, op, ok: true, version: msg.version, results });
      return;
    }
    throw new Error(`Nieznana operacja: ${op}`);
  } catch (err) {
    self.postMessage({
      id,
      epoch,
      op,
      ok: false,
      error: String(err && /** @type {Error} */ (err).message ? /** @type {Error} */ (err).message : err),
    });
  }
};
})();

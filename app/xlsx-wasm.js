// @ts-check
// Szybki odczyt .xlsx przez Rust/WASM (app/wasm/sheet-core.wasm).
// Działa w przeglądarce (z Web Workerem przez Transferable), w samym Workerze oraz w Node.js.
// Zwraca strukturę 100% zgodną z SheetJS `workbook` + gotową mapę `styleIndexMap`,
// `activeSheet`, `frozenRows`, `frozenCols` i `sheetViews` z JEDNEGO rozpakowania ZIP.
(function (global) {
  "use strict";

  /** @type {any} */ let wasm = null;
  /** @type {Promise<boolean>|null} */ let wasmPromise = null;
  /** @type {Worker|null} */ let readWorker = null;
  let readJobSeq = 0;
  /** @type {Map<number, { resolve: (v:any)=>void, reject: (e:Error)=>void }>} */
  const readPending = new Map();

  const BUILTIN_NUM_FMT = {
    0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00",
    9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
    14: "m/d/yy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy",
    18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss",
    22: "m/d/yy h:mm", 37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)",
    39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)",
    45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@",
  };

  // Cache nazw kolumn 0..255 (A..IV) — eliminuje powtarzanie encode_col dla 95 tys. komórek
  /** @type {string[]} */
  const COL_NAMES = new Array(256);
  function computeColName(c) {
    let n = c + 1;
    let s = "";
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }
  for (let i = 0; i < 256; i++) COL_NAMES[i] = computeColName(i);
  function colName(c) {
    return c < COL_NAMES.length ? COL_NAMES[c] : computeColName(c);
  }

  const utf8 = new TextDecoder("utf-8");
  const utf8Enc = new TextEncoder();

  /** Date -> numer seryjny Excela (system 1900, lokalne składowe — identycznie jak app/xlsx-patch.js). */
  function dateToExcelSerial(date) {
    const epoch = Date.UTC(1899, 11, 30);
    const utc = Date.UTC(
      date.getFullYear(), date.getMonth(), date.getDate(),
      date.getHours(), date.getMinutes(), date.getSeconds(), date.getMilliseconds()
    );
    return (utc - epoch) / 86400000;
  }

  /**
   * Serializuje obiekt `edits` + `formulaMaps` + opcjonalne `opts.layout` do bajtów UTF-8 JSON
   * dla `wasm_patch_xlsx`.
   * @param {Record<string, Record<string, any>>} edits
   * @param {Record<string, Record<string, string>>} [formulaMaps]
   * @param {{ layout?: Record<string, any> }} [opts]
   * @returns {Uint8Array}
   */
  function serializePatchRequest(edits, formulaMaps, opts) {
    /** @type {Record<string, { cells: Record<string, any>, formulas?: Record<string, string> }>} */
    const sheets = {};
    for (const sheetName of Object.keys(edits || {})) {
      const srcCells = edits[sheetName];
      if (!srcCells) continue;
      /** @type {Record<string, any>} */
      const outCells = {};
      let count = 0;
      for (const ref of Object.keys(srcCells)) {
        const p = srcCells[ref];
        if (p === undefined) continue;
        if (p === null) {
          outCells[ref] = null;
          count++;
          continue;
        }
        const hasFmt = !!(p.fmt && typeof p.fmt === "object");
        if (p.clear) {
          outCells[ref] = hasFmt ? { clear: true, fmt: p.fmt } : { clear: true };
          count++;
          continue;
        }
        /** @type {Record<string, any>} */
        const item = {};
        if (Number.isInteger(p.xf) && p.xf > 0) item.xf = p.xf;
        if (hasFmt) item.fmt = p.fmt;
        if (p.f) {
          item.f = String(p.f);
          if ("t" in p && p.t != null) item.t = String(p.t);
          if (p.err != null) item.err = String(p.err);
          if (p.dyn && p.ref) {
            item.dyn = true;
            item.ref = String(p.ref);
            if (p.cm) item.cm = Number(p.cm);
          }
          const v = p.v;
          if (v instanceof Date) item.v = dateToExcelSerial(v);
          else if (typeof v === "number") { if (Number.isFinite(v)) item.v = v; }
          else if (typeof v === "boolean") item.v = v;
          else if (typeof v === "string") item.v = v;
          outCells[ref] = item;
          count++;
          continue;
        }
        if (!("t" in p)) {
          if (hasFmt || item.xf) {
            outCells[ref] = item;
            count++;
          }
          continue;
        }
        item.t = String(p.t);
        if (p.t === "s") {
          item.v = String(p.v ?? "");
        } else if (p.t === "e") {
          item.err = p.err != null ? String(p.err) : "";
        } else if (p.t === "d") {
          const num = p.v instanceof Date ? dateToExcelSerial(p.v) : Number(p.v);
          item.v = Number.isFinite(num) ? num : null;
        } else if (p.t === "b") {
          const num = Number(p.v);
          item.v = Number.isFinite(num) ? num : null;
        } else {
          const num = Number(p.v);
          item.v = Number.isFinite(num) ? num : null;
        }
        outCells[ref] = item;
        count++;
      }
      if (!count) continue;
      /** @type {{ cells: Record<string, any>, formulas?: Record<string, string> }} */
      const entry = { cells: outCells };
      const fm = formulaMaps && formulaMaps[sheetName];
      if (fm && Object.keys(fm).length) entry.formulas = fm;
      sheets[sheetName] = entry;
    }

    /** @type {Record<string, any>} */
    const payload = { sheets };
    if (opts && opts.layout) {
      /** @type {Record<string, { cols?: Record<string, number>, rows?: Record<string, number> }>} */
      const layouts = {};
      let hasAnyLayout = false;
      for (const name of Object.keys(opts.layout)) {
        const l = opts.layout[name];
        if (!l) continue;
        const cKeys = Object.keys(l.cols || {});
        const rKeys = Object.keys(l.rows || {});
        if (!cKeys.length && !rKeys.length) continue;
        layouts[name] = {};
        if (cKeys.length) layouts[name].cols = l.cols;
        if (rKeys.length) layouts[name].rows = l.rows;
        hasAnyLayout = true;
      }
      if (hasAnyLayout) payload.layouts = layouts;
    }
    return utf8Enc.encode(JSON.stringify(payload));
  }

  /**
   * Synchroniczny zapis (ZIP raw-copy + bajtowy patch) z gotowego bufora JSON `reqBytes`.
   * Wywoływane w Web Workerze lub bezpośrednio w Node.js.
   * @param {Uint8Array} bytes
   * @param {Uint8Array} reqBytes
   * @returns {Uint8Array}
   */
  function patchXlsxBytes(bytes, reqBytes) {
    if (!wasm || typeof wasm.wasm_patch_xlsx !== "function") {
      throw new Error("sheet-core WASM (patch) nie jest załadowany");
    }
    const inLen = bytes.byteLength;
    const inPtr = wasm.wasm_input_ptr(inLen);
    new Uint8Array(wasm.memory.buffer, inPtr, inLen).set(bytes);

    const reqLen = reqBytes.byteLength;
    const reqPtr = wasm.wasm_req_ptr(reqLen);
    new Uint8Array(wasm.memory.buffer, reqPtr, reqLen).set(reqBytes);

    const ok = wasm.wasm_patch_xlsx(inLen, reqLen);
    if (!ok) {
      const ePtr = wasm.wasm_error_ptr();
      const eLen = wasm.wasm_error_len();
      const msg = eLen ? utf8.decode(new Uint8Array(wasm.memory.buffer, ePtr, eLen)) : "Błąd zapisu XLSX w WASM";
      wasm.wasm_release();
      throw new Error(msg);
    }

    const outLen = wasm.wasm_output_len();
    const outBytes = new Uint8Array(outLen);
    if (outLen > 0) outBytes.set(new Uint8Array(wasm.memory.buffer, wasm.wasm_output_ptr(), outLen));
    wasm.wasm_release();
    return outBytes;
  }

  /**
   * Synchroniczny zapis `.xlsx` w Rust/WASM (Node.js / fallback bez Web Workera).
   * @param {Uint8Array} bytes
   * @param {Record<string, Record<string, any>>} edits
   * @param {Record<string, Record<string, string>>} [formulaMaps]
   * @param {{ layout?: Record<string, any> }} [opts]
   * @returns {Uint8Array}
   */
  function patchXlsx(bytes, edits, formulaMaps, opts) {
    return patchXlsxBytes(bytes, serializePatchRequest(edits, formulaMaps, opts));
  }

  /**
   * Zwraca listę nazw wpisów archiwum ZIP (tylko odczyt Central Directory — ~0,05 ms).
   * @param {Uint8Array} bytes
   * @returns {string[]}
   */
  function zipList(bytes) {
    if (!wasm || typeof wasm.wasm_zip_list !== "function") {
      throw new Error("sheet-core WASM (zip_list) nie jest załadowany");
    }
    const inLen = bytes.byteLength;
    const inPtr = wasm.wasm_input_ptr(inLen);
    new Uint8Array(wasm.memory.buffer, inPtr, inLen).set(bytes);
    const ok = wasm.wasm_zip_list(inLen);
    if (!ok) {
      const ePtr = wasm.wasm_error_ptr();
      const eLen = wasm.wasm_error_len();
      const msg = eLen ? utf8.decode(new Uint8Array(wasm.memory.buffer, ePtr, eLen)) : "Błąd zip_list";
      wasm.wasm_release();
      throw new Error(msg);
    }
    const outLen = wasm.wasm_output_len();
    const text = outLen ? utf8.decode(new Uint8Array(wasm.memory.buffer, wasm.wasm_output_ptr(), outLen)) : "[]";
    wasm.wasm_release();
    return JSON.parse(text);
  }

  /**
   * Odczytuje zdekompresowane bajty jednego wpisu archiwum ZIP (albo `null`, gdy brak).
   * @param {Uint8Array} bytes
   * @param {string} entryPath
   * @returns {Uint8Array|null}
   */
  function zipReadEntry(bytes, entryPath) {
    if (!wasm || typeof wasm.wasm_zip_read !== "function") {
      throw new Error("sheet-core WASM (zip_read) nie jest załadowany");
    }
    const inLen = bytes.byteLength;
    const inPtr = wasm.wasm_input_ptr(inLen);
    new Uint8Array(wasm.memory.buffer, inPtr, inLen).set(bytes);
    const pathBytes = utf8Enc.encode(entryPath);
    const pPtr = wasm.wasm_req_ptr(pathBytes.byteLength);
    new Uint8Array(wasm.memory.buffer, pPtr, pathBytes.byteLength).set(pathBytes);

    const status = wasm.wasm_zip_read(inLen, pathBytes.byteLength);
    if (status === 2) {
      wasm.wasm_release();
      return null;
    }
    if (status !== 1) {
      const ePtr = wasm.wasm_error_ptr();
      const eLen = wasm.wasm_error_len();
      const msg = eLen ? utf8.decode(new Uint8Array(wasm.memory.buffer, ePtr, eLen)) : "Błąd zip_read";
      wasm.wasm_release();
      throw new Error(msg);
    }
    const outLen = wasm.wasm_output_len();
    const outBytes = new Uint8Array(outLen);
    if (outLen > 0) outBytes.set(new Uint8Array(wasm.memory.buffer, wasm.wasm_output_ptr(), outLen));
    wasm.wasm_release();
    return outBytes;
  }

  /**
   * Przepakowuje archiwum ZIP metodą raw-copy (`reqBytes` = UTF-8 JSON `{ replace, remove }`).
   * @param {Uint8Array} bytes
   * @param {Uint8Array} reqBytes
   * @returns {Uint8Array}
   */
  function zipRepackBytes(bytes, reqBytes) {
    if (!wasm || typeof wasm.wasm_zip_repack !== "function") {
      throw new Error("sheet-core WASM (zip_repack) nie jest załadowany");
    }
    const inLen = bytes.byteLength;
    const inPtr = wasm.wasm_input_ptr(inLen);
    new Uint8Array(wasm.memory.buffer, inPtr, inLen).set(bytes);
    const reqLen = reqBytes.byteLength;
    const reqPtr = wasm.wasm_req_ptr(reqLen);
    new Uint8Array(wasm.memory.buffer, reqPtr, reqLen).set(reqBytes);

    const ok = wasm.wasm_zip_repack(inLen, reqLen);
    if (!ok) {
      const ePtr = wasm.wasm_error_ptr();
      const eLen = wasm.wasm_error_len();
      const msg = eLen ? utf8.decode(new Uint8Array(wasm.memory.buffer, ePtr, eLen)) : "Błąd zip_repack";
      wasm.wasm_release();
      throw new Error(msg);
    }
    const outLen = wasm.wasm_output_len();
    const outBytes = new Uint8Array(outLen);
    if (outLen > 0) outBytes.set(new Uint8Array(wasm.memory.buffer, wasm.wasm_output_ptr(), outLen));
    wasm.wasm_release();
    return outBytes;
  }

  function assetVersionQuery() {
    const ver = /** @type {any} */ (global).APP_BUILD_VERSION;
    if (ver) return `?v=${encodeURIComponent(String(ver))}`;
    if (typeof self !== "undefined" && self.location && self.location.search) {
      return self.location.search;
    }
    return "";
  }

  // Zapamiętujemy adres skryptu w chwili ładowania (później `document.currentScript` to `null`!)
  const SCRIPT_SRC =
    typeof document !== "undefined" && document.currentScript
      ? /** @type {HTMLScriptElement} */ (document.currentScript).src || ""
      : "";

  function defaultWasmUrl() {
    if (SCRIPT_SRC) {
      const u = new URL("wasm/sheet-core.wasm", SCRIPT_SRC);
      const cur = new URL(SCRIPT_SRC);
      if (cur.search) u.search = cur.search;
      return u.href;
    }
    if (typeof document === "undefined" && typeof self !== "undefined" && self.location && self.location.href) {
      const u = new URL("wasm/sheet-core.wasm", self.location.href);
      if (self.location.search) u.search = self.location.search;
      return u.href;
    }
    return "app/wasm/sheet-core.wasm" + assetVersionQuery();
  }

  function isWasmReady() {
    return !!wasm;
  }

  /** @param {string} [url] @returns {Promise<boolean>} */
  function initWasm(url) {
    if (wasm) return Promise.resolve(true);
    if (wasmPromise) return wasmPromise;
    if (typeof WebAssembly === "undefined") return Promise.resolve(false);
    wasmPromise = (async () => {
      try {
        const proc = /** @type {any} */ (globalThis).process;
        if (proc && proc.versions && proc.versions.node && typeof module !== "undefined" && /** @type {any} */ (module).require) {
          const req = /** @type {any} */ (module).require;
          const fs = req("fs");
          const path = req("path");
          const file = url || path.join(path.dirname(/** @type {any} */ (module).filename), "wasm", "sheet-core.wasm");
          const bytes = fs.readFileSync(file);
          const inst = await WebAssembly.instantiate(bytes);
          wasm = inst.instance.exports;
          return true;
        }
        const target = url || defaultWasmUrl();
        const resp = await fetch(target);
        if (!resp.ok) return false;
        let inst;
        if (typeof WebAssembly.instantiateStreaming === "function") {
          try {
            inst = await WebAssembly.instantiateStreaming(resp.clone());
          } catch {
            inst = await WebAssembly.instantiate(await resp.arrayBuffer());
          }
        } else {
          inst = await WebAssembly.instantiate(await resp.arrayBuffer());
        }
        wasm = inst.instance.exports;
        return true;
      } catch {
        wasm = null;
        return false;
      }
    })();
    return wasmPromise;
  }

  /** Serial Excela → Date w czasie UTC (tak jak SheetJS { cellDates: true }, przed swbLocalizeFileDates). */
  function excelSerialToUtcDate(serial, date1904) {
    if (!Number.isFinite(serial)) return null;
    if (date1904) {
      const ms = Math.round((serial - 24107) * 86400000);
      return new Date(ms);
    }
    const days = Math.floor(serial);
    const frac = serial - days;
    const adjDays = days < 60 ? days + 1 : days;
    const ms = Math.round((adjDays - 25569 + frac) * 86400000);
    return new Date(ms);
  }

  /**
   * Krok 1 (może biec w Web Workerze): parsuje surowe bajty `.xlsx` w Rust/WASM
   * i zwraca 4 płaskie, transferowalne bufory binarne.
   * @param {Uint8Array} bytes
   */
  function parseXlsxToBuffers(bytes) {
    if (!wasm) throw new Error("sheet-core WASM nie jest załadowany");
    const len = bytes.byteLength;
    const inPtr = wasm.wasm_input_ptr(len);
    new Uint8Array(wasm.memory.buffer, inPtr, len).set(bytes);

    const ok = wasm.wasm_parse_xlsx(len);
    if (!ok) {
      const ePtr = wasm.wasm_error_ptr();
      const eLen = wasm.wasm_error_len();
      const msg = eLen ? utf8.decode(new Uint8Array(wasm.memory.buffer, ePtr, eLen)) : "Błąd parsowania XLSX";
      wasm.wasm_release();
      throw new Error(msg);
    }

    const metaLen = wasm.wasm_meta_len();
    const metaBytes = new Uint8Array(metaLen);
    if (metaLen > 0) metaBytes.set(new Uint8Array(wasm.memory.buffer, wasm.wasm_meta_ptr(), metaLen));

    const strLen = wasm.wasm_strings_len();
    const stringsBuf = new Uint8Array(strLen);
    if (strLen > 0) stringsBuf.set(new Uint8Array(wasm.memory.buffer, wasm.wasm_strings_ptr(), strLen));

    const shOffLen = wasm.wasm_shared_offsets_len();
    const sharedOffsets = new Uint32Array(shOffLen);
    if (shOffLen > 0) sharedOffsets.set(new Uint32Array(wasm.memory.buffer, wasm.wasm_shared_offsets_ptr(), shOffLen));

    const cellsLen = wasm.wasm_cells_len();
    const cellsBuf = new Uint8Array(cellsLen);
    if (cellsLen > 0) cellsBuf.set(new Uint8Array(wasm.memory.buffer, wasm.wasm_cells_ptr(), cellsLen));

    wasm.wasm_release();
    return { metaBytes, stringsBuf, sharedOffsets, cellsBuf };
  }

  /**
   * Krok 2 (na głównym wątku — zero ZIP/XML): składa gotowy obiekt `workbook`
   * zgodny 1:1 ze strukturą SheetJS + `styleIndexMap`, `activeSheet`, `frozenRows`, `sheetViews`.
   * @param {{ metaBytes: Uint8Array, stringsBuf: Uint8Array, sharedOffsets: Uint32Array, cellsBuf: Uint8Array }} buffers
   * @param {any} [XLSXRef]
   */
  function materializeWorkbook(buffers, XLSXRef) {
    const { metaBytes, stringsBuf, sharedOffsets, cellsBuf } = buffers;
    const meta = JSON.parse(utf8.decode(metaBytes));

    const sharedCount = meta.sharedCount || 0;
    /** @type {string[]} */
    const sharedStrings = new Array(sharedCount);
    for (let i = 0; i < sharedCount; i++) {
      const off = sharedOffsets[i * 2];
      const slen = sharedOffsets[i * 2 + 1];
      sharedStrings[i] = slen === 0 ? "" : utf8.decode(stringsBuf.subarray(off, off + slen));
    }

    const styles = meta.Styles || { NumberFmt: {}, Fonts: [], Fills: [], Borders: [], CellXf: [] };
    const customNumFmt = styles.NumberFmt || {};
    const fills = styles.Fills || [];
    const cellXfs = styles.CellXf || [];
    const xfCount = cellXfs.length;
    /** @type {(string|undefined)[]} */ const xfFmt = new Array(xfCount);
    /** @type {any[]} */ const xfFill = new Array(xfCount);
    for (let i = 0; i < xfCount; i++) {
      const xf = cellXfs[i];
      const fid = xf.numFmtId || 0;
      const code = customNumFmt[fid] !== undefined ? customNumFmt[fid] : BUILTIN_NUM_FMT[fid];
      xfFmt[i] = code;
      const fill = fills[xf.fillId || 0];
      xfFill[i] = fill && (fill.patternType || fill.gradient) ? fill : undefined;
    }

    const ssf = XLSXRef && XLSXRef.SSF && typeof XLSXRef.SSF.format === "function" ? XLSXRef.SSF : null;
    const date1904 = !!meta.date1904;

    const cellsLen = cellsBuf.byteLength;
    const dv = new DataView(cellsBuf.buffer, cellsBuf.byteOffset, cellsLen);
    let pos = 0;
    /** @type {Record<string, any>} */
    const sheets = {};
    /** @type {Map<string, Map<string, number>>} */
    const styleIndexMap = new Map();
    /** @type {Map<string, number>} */
    const frozenRows = new Map();
    /** @type {Map<string, number>} */
    const frozenCols = new Map();
    /** @type {Map<string, any>} */
    const sheetViews = new Map();
    /** @type {Map<string, string>} */
    const sheetTailXml = new Map();

    const sheetNames = meta.SheetNames || [];
    const sheetMetaList = meta.sheets || [];

    for (let si = 0; si < sheetNames.length; si++) {
      const name = sheetNames[si];
      const sm = sheetMetaList[si] || {};
      /** @type {Record<string, any>} */
      const ws = {};
      ws["!ref"] = sm.ref || "A1";
      if (sm.autofilter) ws["!autofilter"] = { ref: sm.autofilter };
      if (Array.isArray(sm.merges) && sm.merges.length) {
        ws["!merges"] = sm.merges.map((/** @type {number[]} */ m) => ({
          s: { c: m[1], r: m[0] },
          e: { c: m[3], r: m[2] },
        }));
      }

      if (Array.isArray(sm.cols) && sm.cols.length) {
        const colsArr = [];
        for (let ci = 0; ci < sm.cols.length; ci++) {
          const c = sm.cols[ci];
          const cMin = Math.max(0, (c.min || 1) - 1);
          const cMax = Math.min(Math.max(cMin, (c.max || c.min || 1) - 1), cMin + 512);
          const entry = {};
          if (typeof c.width === "number" && Number.isFinite(c.width)) {
            entry.width = c.width;
            entry.wpx = Math.round(c.width * 6);
            entry.wch = Math.max(0, Math.round(((c.width * 6 - 5) / 6) * 100) / 100);
          }
          if (c.hidden) entry.hidden = true;
          if (c.customWidth) entry.customwidth = "1";
          for (let k = cMin; k <= cMax; k++) colsArr[k] = entry;
        }
        if (colsArr.length) ws["!cols"] = colsArr;
      }

      if (Array.isArray(sm.rows) && sm.rows.length) {
        const rowsArr = [];
        for (let ri = 0; ri < sm.rows.length; ri++) {
          const r = sm.rows[ri];
          const entry = {};
          if (typeof r.hpt === "number" && Number.isFinite(r.hpt)) {
            entry.hpt = r.hpt;
            entry.hpx = r.hpt;
          }
          if (r.hidden) entry.hidden = true;
          rowsArr[r.r] = entry;
        }
        if (rowsArr.length) ws["!rows"] = rowsArr;
      }

      if (sm.view) {
        sheetViews.set(name, {
          topLeft: sm.view.topLeft || "",
          defaultRowPt: sm.view.defaultRowPt || 0,
          frozen: !!sm.view.frozen,
          zoom: sm.view.zoom > 0 ? sm.view.zoom : 1,
        });
        if (sm.view.frozenRows >= 1 && sm.view.frozenRows <= 100) frozenRows.set(name, sm.view.frozenRows);
        if (sm.view.frozenCols >= 1) frozenCols.set(name, sm.view.frozenCols);
      }

      /** @type {Map<string, number>} */
      const xfMap = new Map();
      const cellCount = pos + 4 <= cellsLen ? dv.getUint32(pos, true) : 0;
      pos += 4;

      for (let i = 0; i < cellCount; i++) {
        const r0 = dv.getUint32(pos, true);
        const c0 = dv.getUint16(pos + 4, true);
        const xf = dv.getInt16(pos + 6, true);
        const flags = cellsBuf[pos + 8];
        pos += 9;

        const btype = flags & 0x0f;
        const hasF = (flags & 0x10) !== 0;
        const hasArrayRef = (flags & 0x20) !== 0;
        const addr = colName(c0) + (r0 + 1);

        /** @type {any} */
        let cell;
        if (btype === 1) {
          const num = dv.getFloat64(pos, true);
          pos += 8;
          cell = { t: "n", v: num };
        } else if (btype === 2) {
          const serial = dv.getFloat64(pos, true);
          pos += 8;
          const dt = excelSerialToUtcDate(serial, date1904);
          cell = dt ? { t: "d", v: dt } : { t: "n", v: serial };
          if (dt && ssf) {
            const fmt = xf >= 0 ? xfFmt[xf] : undefined;
            if (fmt && fmt !== "General") {
              try {
                const w = ssf.format(fmt, serial);
                if (w != null && w !== "") cell.w = w;
              } catch { /* uzupełni swbFillMissingCellText */ }
            }
          }
        } else if (btype === 3) {
          const sIdx = dv.getUint32(pos, true);
          pos += 4;
          const s = sIdx < sharedCount ? sharedStrings[sIdx] : "";
          cell = { t: "s", v: s };
        } else if (btype === 4) {
          const off = dv.getUint32(pos, true);
          const slen = dv.getUint32(pos + 4, true);
          pos += 8;
          const s = slen === 0 ? "" : utf8.decode(stringsBuf.subarray(off, off + slen));
          cell = { t: "s", v: s };
        } else if (btype === 5) {
          const bv = cellsBuf[pos] !== 0;
          pos += 1;
          cell = { t: "b", v: bv };
        } else if (btype === 6) {
          const off = dv.getUint32(pos, true);
          const slen = dv.getUint32(pos + 4, true);
          pos += 8;
          const errStr = slen === 0 ? "#VALUE!" : utf8.decode(stringsBuf.subarray(off, off + slen));
          cell = { t: "e", v: errStr, w: errStr };
        } else if (btype === 7) {
          const off = dv.getUint32(pos, true);
          const slen = dv.getUint32(pos + 4, true);
          pos += 8;
          const iso = slen === 0 ? "" : utf8.decode(stringsBuf.subarray(off, off + slen));
          const dt = new Date(iso);
          cell = Number.isNaN(dt.getTime()) ? { t: "s", v: iso } : { t: "d", v: dt };
        } else {
          cell = hasF ? { t: "z", v: 0 } : { t: "z" };
        }

        if (hasF) {
          const fOff = dv.getUint32(pos, true);
          const fLen = dv.getUint32(pos + 4, true);
          pos += 8;
          if (fLen > 0) cell.f = utf8.decode(stringsBuf.subarray(fOff, fOff + fLen));
        }
        if (hasArrayRef) {
          const aOff = dv.getUint32(pos, true);
          const aLen = dv.getUint32(pos + 4, true);
          pos += 8;
          if (aLen > 0) cell.F = utf8.decode(stringsBuf.subarray(aOff, aOff + aLen));
        }

        if (xf >= 0) {
          xfMap.set(addr, xf);
          const fmt = xfFmt[xf];
          if (fmt !== undefined) {
            cell.z = fmt;
            if (btype === 1 && fmt !== "General" && fmt !== "@" && ssf) {
              try {
                const w = ssf.format(fmt, cell.v);
                if (w != null && w !== "") cell.w = w;
              } catch { /* fallback do swbFillMissingCellText */ }
            }
          }
          const fill = xfFill[xf];
          if (fill) cell.s = fill;
        }

        ws[addr] = cell;
      }

      if (Array.isArray(sm.hyperlinks)) {
        for (let hi = 0; hi < sm.hyperlinks.length; hi++) {
          const hl = sm.hyperlinks[hi];
          if (!ws[hl.r]) ws[hl.r] = { t: "z" };
          ws[hl.r].l = { Target: hl.t };
        }
      }

      if (Array.isArray(sm.comments)) {
        for (let ci = 0; ci < sm.comments.length; ci++) {
          const cm = sm.comments[ci];
          if (!ws[cm.r]) ws[cm.r] = { t: "z" };
          if (!Array.isArray(ws[cm.r].c)) ws[cm.r].c = [];
          ws[cm.r].c.push({ a: cm.a || "", t: cm.t || "", T: !!cm.T });
        }
      }

      if (typeof sm.cfDvXml === "string" && sm.cfDvXml) sheetTailXml.set(name, sm.cfDvXml);
      if (xfMap.size) styleIndexMap.set(name, xfMap);
      sheets[name] = ws;
    }

    const wbSheets = (meta.Workbook && meta.Workbook.Sheets) || [];
    const visible = (idx) => !wbSheets[idx] || !wbSheets[idx].Hidden;
    const activeTab = typeof meta.activeTab === "number" ? meta.activeTab : -1;
    const activeSheet = (activeTab >= 0 && sheetNames[activeTab] && visible(activeTab))
      ? sheetNames[activeTab]
      : (sheetNames.find((/** @type {string} */ _, /** @type {number} */ idx) => visible(idx)) || sheetNames[0] || "");

    const workbook = {
      SheetNames: sheetNames,
      Sheets: sheets,
      Workbook: meta.Workbook || { Sheets: [], Names: [], WBProps: { date1904 } },
      Styles: styles,
      Themes: meta.Themes || { themeElements: { clrScheme: [] } },
      bookType: "xlsx",
    };

    const cfDvMeta = {
      dxfsXml: typeof meta.dxfsXml === "string" ? meta.dxfsXml : null,
      tables: Array.isArray(meta.tables) ? meta.tables : [],
      sheetTailXml,
    };

    return { workbook, styleIndexMap, activeSheet, frozenRows, frozenCols, sheetViews, cfDvMeta };
  }

  /** Synchroniczne parsowanie (Node.js / fallback gdy brak Web Workera). */
  function parseXlsx(bytes, XLSXRef) {
    return materializeWorkbook(parseXlsxToBuffers(bytes), XLSXRef);
  }

  function getReadWorker() {
    if (readWorker) return readWorker;
    if (typeof Worker === "undefined") return null;
    try {
      const w = new Worker("app/xlsx-read-worker.js" + assetVersionQuery());
      w.onmessage = (ev) => {
        const msg = ev.data || {};
        const p = readPending.get(msg.id);
        if (!p) return;
        readPending.delete(msg.id);
        if (msg.ok) p.resolve(msg.op === "parse" || !msg.op ? msg.buffers : msg.result);
        else p.reject(new Error(msg.error || "Błąd workera XLSX"));
      };
      w.onerror = () => {
        for (const p of readPending.values()) p.reject(new Error("Worker XLSX przestał działać"));
        readPending.clear();
        try { w.terminate(); } catch { /* noop */ }
        readWorker = null;
      };
      readWorker = w;
      return w;
    } catch {
      return null;
    }
  }

  /**
   * Asynchroniczne parsowanie `.xlsx`: ciężkie ZIP + XML + shared formulas lecą w Web Workerze
   * (Rust/WASM), a 4 płaskie bufory wracają przez Transferable bez kopiowania.
   * @param {Uint8Array} bytes
   * @param {any} [XLSXRef]
   */
  async function parseXlsxAsync(bytes, XLSXRef) {
    // Szybki test sygnatury ZIP ("PK\x03\x04") — stare .xls natychmiast spadają do SheetJS bez uruchamiania Workera
    if (!bytes || bytes.byteLength < 22 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
      return null;
    }
    const w = getReadWorker();
    if (w) {
      try {
        const id = ++readJobSeq;
        // Kopiujemy tylko bajty wejściowe (originalFileBytes musi zostać nietknięte do zapisu ZIP-patch!)
        const copy = new Uint8Array(bytes.byteLength);
        copy.set(bytes);
        const buffers = await new Promise((resolve, reject) => {
          readPending.set(id, { resolve, reject });
          w.postMessage({ id, bytes: copy }, [copy.buffer]);
        });
        return materializeWorkbook(buffers, XLSXRef);
      } catch {
        // Fallback na lokalny WASM w tym samym wątku
      }
    }
    const ok = await initWasm();
    if (!ok) return null;
    return parseXlsx(bytes, XLSXRef);
  }

  /**
   * Asynchroniczny zapis `.xlsx` (raw-copy ZIP + bajtowy patch + StyleWriter + layout)
   * w tym samym Web Workerze, z cichym fallbackiem na lokalny WASM w głównym wątku.
   * @param {Uint8Array} bytes
   * @param {Record<string, Record<string, any>>} edits
   * @param {Record<string, Record<string, string>>} [formulaMaps]
   * @param {{ layout?: Record<string, any> }} [opts]
   * @returns {Promise<Uint8Array|null>}
   */
  async function patchXlsxAsync(bytes, edits, formulaMaps, opts) {
    if (!bytes || bytes.byteLength < 22 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
      return null;
    }
    const reqBytes = serializePatchRequest(edits, formulaMaps, opts);
    const w = getReadWorker();
    if (w) {
      try {
        const id = ++readJobSeq;
        // Kopiujemy bajty wejściowe (originalFileBytes musi pozostać nietknięte dla kolejnych zapisów)
        const copy = new Uint8Array(bytes.byteLength);
        copy.set(bytes);
        const reqCopy = new Uint8Array(reqBytes.byteLength);
        reqCopy.set(reqBytes);
        /** @type {Uint8Array} */
        const result = await new Promise((resolve, reject) => {
          readPending.set(id, { resolve, reject });
          w.postMessage({ id, op: "patch", bytes: copy, reqBytes: reqCopy }, [copy.buffer, reqCopy.buffer]);
        });
        return result;
      } catch {
        // Fallback na lokalny WASM w tym samym wątku
      }
    }
    const ok = await initWasm();
    if (!ok) return null;
    return patchXlsxBytes(bytes, reqBytes);
  }

  /**
   * Asynchroniczne raw-copy przepakowanie ZIP w Web Workerze (tylko zmienione/usunięte wpisy).
   * @param {Uint8Array} bytes
   * @param {Record<string, string>} replaceMap
   * @param {string[]} removeList
   * @returns {Promise<Uint8Array|null>}
   */
  async function zipRepackAsync(bytes, replaceMap, removeList) {
    if (!bytes || bytes.byteLength < 22 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
      return null;
    }
    const reqBytes = utf8Enc.encode(JSON.stringify({ replace: replaceMap, remove: removeList }));
    const w = getReadWorker();
    if (w) {
      try {
        const id = ++readJobSeq;
        const copy = new Uint8Array(bytes.byteLength);
        copy.set(bytes);
        const reqCopy = new Uint8Array(reqBytes.byteLength);
        reqCopy.set(reqBytes);
        /** @type {Uint8Array} */
        const result = await new Promise((resolve, reject) => {
          readPending.set(id, { resolve, reject });
          w.postMessage({ id, op: "repack", bytes: copy, reqBytes: reqCopy }, [copy.buffer, reqCopy.buffer]);
        });
        return result;
      } catch {
        // Fallback na lokalny WASM
      }
    }
    const ok = await initWasm();
    if (!ok) return null;
    return zipRepackBytes(bytes, reqBytes);
  }

  let zipSessionSeq = 0;

  /**
   * Wysyła pojedyncze zlecenie do Web Workera z opcjonalnym Transferable.
   * @param {Worker} w
   * @param {Record<string, any>} payload
   * @param {Transferable[]} [xfer]
   * @returns {Promise<any>}
   */
  function callWorker(w, payload, xfer) {
    const id = ++readJobSeq;
    return new Promise((resolve, reject) => {
      readPending.set(id, { resolve, reject });
      if (xfer && xfer.length) w.postMessage({ id, ...payload }, xfer);
      else w.postMessage({ id, ...payload });
    });
  }

  /**
   * Tworzy lekki obiekt kompatybilny z podzbiorem API `JSZip` (`.files`, `.file(path)`,
   * `.file(path, data)`, `.remove(path)`), oparty w 100% na Rust/WASM raw-copy ZIP.
   * W przeglądarce cała sesja biegnie w Web Workerze (jeden WASM w RAM, zero kolizji z CSP);
   * w Node.js używa bezpośrednio lokalnego modułu WASM.
   * @param {Uint8Array} bytes
   */
  async function createWasmZipProxy(bytes) {
    if (!bytes || bytes.byteLength < 22 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
      return null;
    }

    const w = getReadWorker();
    /** @type {number} */ let sid = 0;
    /** @type {string[]} */ let names;
    let useWorker = false;

    if (w) {
      try {
        sid = ++zipSessionSeq;
        const copy = new Uint8Array(bytes.byteLength);
        copy.set(bytes);
        names = await callWorker(w, { op: "zipOpen", sid, bytes: copy }, [copy.buffer]);
        useWorker = true;
      } catch {
        useWorker = false;
      }
    }

    if (!useWorker) {
      const ok = await initWasm();
      if (!ok || typeof wasm.wasm_zip_list !== "function") return null;
      names = zipList(bytes);
    }

    /** @type {Record<string, boolean>} */
    const files = {};
    /** @type {Map<string, string>} */
    const lowerToCanon = new Map();
    for (const n of names) {
      files[n] = true;
      lowerToCanon.set(n.toLowerCase(), n);
    }

    /** @type {Map<string, string>} */
    const readCache = new Map();
    /** @type {Map<string, string>} */
    const dirty = new Map();
    /** @type {Set<string>} */
    const removed = new Set();
    let closed = false;

    const norm = (/** @type {string} */ p) => String(p || "").replace(/^\/+/, "").replace(/\\/g, "/");
    const canonOf = (/** @type {string} */ p) => {
      const n = norm(p);
      return lowerToCanon.get(n.toLowerCase()) || n;
    };

    const proxy = {
      files,
      /** @param {string} path @param {string|Uint8Array} [data] */
      file(path, data) {
        const key = canonOf(path);
        if (arguments.length >= 2) {
          const text = data instanceof Uint8Array ? utf8.decode(data) : String(data ?? "");
          removed.delete(key);
          dirty.set(key, text);
          readCache.set(key, text);
          files[key] = true;
          lowerToCanon.set(key.toLowerCase(), key);
          return proxy;
        }
        if (removed.has(key) || !files[key]) return null;
        return {
          /** @param {string} [type] */
          async async(type) {
            if (dirty.has(key)) {
              const s = /** @type {string} */ (dirty.get(key));
              return type === "uint8array" ? utf8Enc.encode(s) : s;
            }
            if (readCache.has(key)) {
              const s = /** @type {string} */ (readCache.get(key));
              return type === "uint8array" ? utf8Enc.encode(s) : s;
            }
            /** @type {Uint8Array|null} */
            const raw = useWorker && w
              ? await callWorker(w, { op: "zipRead", sid, path: key })
              : zipReadEntry(bytes, key);
            if (!raw) return type === "uint8array" ? new Uint8Array(0) : "";
            const s = utf8.decode(raw);
            readCache.set(key, s);
            return type === "uint8array" ? raw : s;
          },
        };
      },
      /** @param {string} path */
      remove(path) {
        const key = canonOf(path);
        dirty.delete(key);
        readCache.delete(key);
        delete files[key];
        removed.add(key);
        return proxy;
      },
      hasChanges() {
        return dirty.size > 0 || removed.size > 0;
      },
      async close() {
        if (closed) return;
        closed = true;
        if (useWorker && w) {
          try { await callWorker(w, { op: "zipClose", sid }); } catch { /* noop */ }
        }
      },
      async commit() {
        if (!dirty.size && !removed.size) {
          await proxy.close();
          return bytes;
        }
        /** @type {Record<string, string>} */
        const replaceObj = {};
        dirty.forEach((v, k) => { replaceObj[k] = v; });
        const reqBytes = utf8Enc.encode(JSON.stringify({ replace: replaceObj, remove: Array.from(removed) }));
        if (useWorker && w) {
          closed = true;
          const reqCopy = new Uint8Array(reqBytes.byteLength);
          reqCopy.set(reqBytes);
          /** @type {Uint8Array} */
          const out = await callWorker(w, { op: "zipCommit", sid, reqBytes: reqCopy }, [reqCopy.buffer]);
          return out;
        }
        const out = zipRepackBytes(bytes, reqBytes);
        if (!out) throw new Error("WASM zip_repack niedostępny");
        return out;
      },
    };
    return proxy;
  }

  const API = {
    initWasm,
    isWasmReady,
    parseXlsxToBuffers,
    materializeWorkbook,
    parseXlsx,
    parseXlsxAsync,
    serializePatchRequest,
    patchXlsxBytes,
    patchXlsx,
    patchXlsxAsync,
    zipList,
    zipReadEntry,
    zipRepackBytes,
    zipRepackAsync,
    createWasmZipProxy,
  };
  /** @type {any} */ (global).SWB_XLSX_WASM = API;
  if (typeof module !== "undefined" && module.exports) module.exports = API;
})(typeof self !== "undefined" ? self : globalThis);

// @ts-check
// Dedykowany Web Worker do odczytu i zapisu (ZIP-patch) plików .xlsx w Rust/WASM
// (zero blokowania głównego wątku, jeden egzemplarz sheet-core.wasm w pamięci RAM).
// Używa tego samego ?v=... co precache Service Workera, dzięki czemu działa również offline.
importScripts("xlsx-wasm.js" + self.location.search);

const wasmUrl = "wasm/sheet-core.wasm" + self.location.search;
const api = /** @type {any} */ (self).SWB_XLSX_WASM;
const readyPromise = api ? api.initWasm(wasmUrl) : Promise.resolve(false);

/** Krótkotrwały cache otwartego archiwum dla sesji WasmZipProxy (bytes wysyłane do Workera tylko raz). */
/** @type {Map<number, Uint8Array>} */
const zipSessions = new Map();

self.onmessage = async (event) => {
  const msg = event.data || {};
  const id = msg.id;
  const op = msg.op || "parse";
  try {
    const ok = await readyPromise;
    if (!ok) throw new Error("WASM niedostępny");
    if (op === "ping") { // wątek i moduł są gotowe
      self.postMessage({ id, op, ok: true, result: true });
      return;
    }
    if (op === "patch") {
      const result = api.patchXlsxBytes(msg.bytes, msg.reqBytes);
      /** @type {any} */ (self).postMessage({ id, op: "patch", ok: true, result }, [result.buffer]);
      return;
    }
    if (op === "repack") {
      const result = api.zipRepackBytes(msg.bytes, msg.reqBytes);
      /** @type {any} */ (self).postMessage({ id, op: "repack", ok: true, result }, [result.buffer]);
      return;
    }
    if (op === "zipOpen") {
      zipSessions.set(msg.sid, msg.bytes);
      const list = api.zipList(msg.bytes);
      /** @type {any} */ (self).postMessage({ id, op: "zipOpen", ok: true, result: list });
      return;
    }
    if (op === "zipRead") {
      const bytes = zipSessions.get(msg.sid);
      if (!bytes) throw new Error("Nieznana sesja ZIP");
      const entry = api.zipReadEntry(bytes, msg.path);
      if (entry) {
        /** @type {any} */ (self).postMessage({ id, op: "zipRead", ok: true, result: entry }, [entry.buffer]);
      } else {
        /** @type {any} */ (self).postMessage({ id, op: "zipRead", ok: true, result: null });
      }
      return;
    }
    if (op === "zipCommit") {
      const bytes = zipSessions.get(msg.sid);
      zipSessions.delete(msg.sid);
      if (!bytes) throw new Error("Nieznana sesja ZIP");
      const result = api.zipRepackBytes(bytes, msg.reqBytes);
      /** @type {any} */ (self).postMessage({ id, op: "zipCommit", ok: true, result }, [result.buffer]);
      return;
    }
    if (op === "zipClose") {
      zipSessions.delete(msg.sid);
      /** @type {any} */ (self).postMessage({ id, op: "zipClose", ok: true, result: true });
      return;
    }
    const buffers = api.parseXlsxToBuffers(msg.bytes);
    /** @type {Transferable[]} */
    const xfer = [
      buffers.metaBytes.buffer,
      buffers.stringsBuf.buffer,
      buffers.sharedOffsets.buffer,
      buffers.cellsBuf.buffer,
    ];
    /** @type {any} */ (self).postMessage({ id, op: "parse", ok: true, buffers }, xfer);
  } catch (err) {
    self.postMessage({ id, op, ok: false, error: String(err && /** @type {Error} */ (err).message ? /** @type {Error} */ (err).message : err) });
  }
};

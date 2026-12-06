// @ts-check
// Dedykowany Web Worker do odczytu .xlsx w Rust/WASM (zero blokowania głównego wątku).
// Używa tego samego ?v=... co precache Service Workera, dzięki czemu działa również offline.
importScripts("xlsx-wasm.js" + self.location.search);

const wasmUrl = "wasm/sheet-core.wasm" + self.location.search;
const api = /** @type {any} */ (self).SWB_XLSX_WASM;
const readyPromise = api ? api.initWasm(wasmUrl) : Promise.resolve(false);

self.onmessage = async (event) => {
  const msg = event.data || {};
  const id = msg.id;
  try {
    const ok = await readyPromise;
    if (!ok) throw new Error("WASM niedostępny");
    const buffers = api.parseXlsxToBuffers(msg.bytes);
    /** @type {Transferable[]} */
    const xfer = [
      buffers.metaBytes.buffer,
      buffers.stringsBuf.buffer,
      buffers.sharedOffsets.buffer,
      buffers.cellsBuf.buffer,
    ];
    /** @type {any} */ (self).postMessage({ id, ok: true, buffers }, xfer);
  } catch (err) {
    self.postMessage({ id, ok: false, error: String(err && /** @type {Error} */ (err).message ? /** @type {Error} */ (err).message : err) });
  }
};

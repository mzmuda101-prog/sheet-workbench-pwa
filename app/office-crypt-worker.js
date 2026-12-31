// @ts-check
// office-crypt-worker.js — pliki Office z hasłem w osobnym wątku (klocek rust/office-crypt).
// Worker, bo CSP strony nie wpuszcza WebAssembly. Adresy z tym samym ?v=… co w sw.js, więc działa też offline.

const at = (/** @type {string} */ path) => new URL(path + self.location.search, import.meta.url).href;

const ready = (async () => {
  const [{ loadOfficeCrypt }, wasm] = await Promise.all([import(at("./office-crypt.js")), fetch(at("./wasm/office-crypt.wasm"))]);
  if (!wasm.ok) throw new Error(`office-crypt.wasm: ${wasm.status}`);
  return loadOfficeCrypt(await wasm.arrayBuffer());
})();
ready.then(() => self.postMessage({ ready: true }), () => {}); // błąd wraca w odpowiedzi na pierwsze zlecenie

self.onmessage = async ({ data }) => {
  const { id, op, bytes, password } = data;
  try {
    const crypt = await ready.catch((e) => { throw Object.assign(new Error(String(e?.message || e)), { code: "load" }); });
    /** @type {Uint8Array} */
    const result = await crypt[op](bytes, password);
    /** @type {any} */ (self).postMessage({ id, result }, [result.buffer]);
  } catch (e) {
    self.postMessage({ id, code: e?.code || "failed", error: String(e?.message || e) });
  }
};

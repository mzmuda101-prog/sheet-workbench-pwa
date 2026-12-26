// @ts-check
// Pliki Office z hasłem: te same bajty i hasło dla .docx, .xlsx i .pptx, bez sieci i bez wiedzy o treści.
// Uruchamiaj w Workerze: liczenie klucza z hasła trwa ułamek sekundy, a w Sheet CSP strony
// (bez 'wasm-unsafe-eval') i tak nie wpuszcza WASM na główny wątek.

const CODES = ["ok", "password-required", "wrong-password", "unsupported", "damaged", "too-large", "bad-password", "not-encrypted"];

/** `code` to jedna z nazw z CODES; `message` jest techniczne, po angielsku, bez hasła i treści. */
export class OfficeCryptError extends Error {
  /** @param {string} code @param {string} message */
  constructor(code, message) {
    super(message);
    this.name = "OfficeCryptError";
    this.code = code;
  }
}

/** @param {WebAssembly.Module} module @param {"decrypt" | "encrypt"} operation @param {Uint8Array} bytes @param {string} password */
async function run(module, operation, bytes, password) {
  // Świeża instancja na każdą operację: pamięć WASM nigdy nie maleje, a po operacji
  // znika razem z kluczem i odszyfrowaną treścią.
  const instance = await WebAssembly.instantiate(module, {
    env: {
      random_fill: (/** @type {number} */ ptr, /** @type {number} */ len) => {
        crypto.getRandomValues(new Uint8Array(wasm.memory.buffer, ptr, len));
      },
    },
  });
  const wasm = /** @type {any} */ (instance.exports);
  const write = (/** @type {(len: number) => number} */ reserve, /** @type {Uint8Array} */ data) => {
    const ptr = reserve(data.length); // najpierw rezerwacja: powiększenie pamięci odłącza stary bufor
    new Uint8Array(wasm.memory.buffer, ptr, data.length).set(data);
  };
  let status;
  try {
    write(wasm.input, bytes);
    write(wasm.password, new TextEncoder().encode(password));
    status = wasm[operation]();
  } catch (e) {
    // Brak pamięci albo błąd w bibliotece zatrzymuje WASM; plik wejściowy jest nietknięty.
    throw new OfficeCryptError("failed", String(e));
  }
  const output = new Uint8Array(wasm.memory.buffer, wasm.output_ptr(), wasm.output_len()).slice();
  if (status !== 0) throw new OfficeCryptError(CODES[status] ?? "failed", new TextDecoder().decode(output));
  return output;
}

/** @param {WebAssembly.Module | BufferSource} wasm skompilowany moduł albo bajty office-crypt.wasm */
export async function loadOfficeCrypt(wasm) {
  const module = wasm instanceof WebAssembly.Module ? wasm : await WebAssembly.compile(wasm);
  return {
    /** Puste hasło znaczy „nie podano” (błąd password-required). @param {Uint8Array} file @param {string} [password] */
    decrypt: (file, password = "") => run(module, "decrypt", file, password),
    /** @param {Uint8Array} file @param {string} password */
    encrypt: (file, password) => run(module, "encrypt", file, password),
  };
}

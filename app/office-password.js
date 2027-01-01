// @ts-check
// office-password.js — pliki .xlsx/.xlsm z hasłem do otwarcia (Excel: „Szyfruj przy użyciu hasła”).
//
// Samo szyfrowanie robi klocek rust/office-crypt w Workerze (office-crypt-worker.js), ładowany dopiero przy
// pierwszym pliku z hasłem. Tu są zasady aplikacji:
//   - hasło żyje tylko w pamięci tej karty: nie wolno go zapisać, wypisać do log() ani dołożyć do zgłoszenia błędu,
//   - `originalFileBytes` i skoroszyt są jawne (też tylko w pamięci), a wszystko, co wychodzi na dysk albo do pamięci
//     przeglądarki, przechodzi przez swbSeal; gdy szyfrowanie zawiedzie, nie wychodzi nic,
//   - świadomy eksport (CSV, Excel, PDF, kopia zanonimizowana) pyta najpierw przez swbConfirmPlainCopy.

/** Hasło otwartego pliku; null = plik bez hasła. Zmienia je tylko handleFile, razem ze skoroszytem.
 * @type {string | null} */
let swbFilePassword = null;

/** Zaszyfrowana postać jawnych bajtów: szkic nie szyfruje całego pliku od nowa przy każdej zmianie.
 * @type {WeakMap<Uint8Array, { password: string, sealed: Uint8Array }>} */
const swbSealedCopies = new WeakMap();

const swbOfficeCrypt = (() => {
  /** @type {Worker | null} */
  let worker = null;
  let lastId = 0;
  /** @type {Map<number, { resolve: (bytes: Uint8Array) => void, reject: (e: Error) => void, limit: number }>} */
  const waiting = new Map();
  // Worker, który zamilkł bez błędu, zostawiłby „Zapisz” bez końca i bez słowa. Mac szyfruje 100 MB w kilka sekund,
  // więc minuta + 5 s na każdy MB to zapas także dla starego telefonu. Liczymy tyknięcia, a nie godzinę: gdy system
  // uśpi kartę, stoi i Worker, i licznik. Zlecenia idą po kolei, więc czas biegnie od ostatniej odpowiedzi.
  let silent = 0;
  let watch = 0;
  const limitSeconds = (/** @type {Uint8Array} */ bytes) => 60 + 5 * Math.ceil(bytes.length / 1e6);
  function tick() {
    const first = waiting.values().next().value;
    if (!first) { clearInterval(watch); watch = 0; } else if (++silent > first.limit) drop(t("passwordTimeout"), "timeout");
  }
  const failure = (/** @type {string} */ code, /** @type {string} */ detail) => Object.assign(new Error(detail || code), { code });

  // Worker, który się nie wczytał, zostałby zepsuty do końca sesji: następna próba dostaje nowy.
  function drop(/** @type {string} */ detail, code = "load") {
    worker?.terminate();
    worker = null;
    waiting.forEach((w) => w.reject(failure(code, detail)));
    waiting.clear();
  }
  function start() {
    const w = new Worker(`app/office-crypt-worker.js?v=${encodeURIComponent(APP_BUILD_VERSION)}`, { type: "module", name: "office-crypt" });
    /** @type {(v?: any) => void} */
    let loaded = () => {};
    // Sam moduł (z sieci albo z pamięci offline) ma krótszy limit niż szyfrowanie dużego pliku.
    swbWithin(new Promise((resolve) => { loaded = resolve; }), SWB_OPEN_LIMITS.libs).catch((e) => { if (worker === w) drop(e.message); });
    w.onmessage = ({ data }) => {
      loaded();
      silent = 0;
      const job = waiting.get(data.id);
      if (!job) return;
      if (data.code === "load") { drop(data.error); return; }
      waiting.delete(data.id);
      if (data.result) job.resolve(data.result); else job.reject(failure(data.code, data.error));
    };
    w.onerror = (e) => { loaded(); if (worker === w) drop(e.message); };
    return w;
  }
  /** @param {"decrypt" | "encrypt"} op @param {Uint8Array} bytes @param {string} password @returns {Promise<Uint8Array>} */
  const run = (op, bytes, password) => new Promise((resolve, reject) => {
    let id = 0;
    try {
      worker ||= start();
      id = ++lastId;
      if (!waiting.size) silent = 0;
      watch ||= window.setInterval(tick, 1000);
      waiting.set(id, { resolve, reject, limit: limitSeconds(bytes) });
      worker.postMessage({ id, op, bytes, password });
    } catch (e) {
      if (id) waiting.delete(id);
      reject(failure("load", e?.message));
    }
  });
  function releaseIdle() {
    if (!worker || waiting.size > 0) return false;
    try { worker.terminate(); } catch { /* noop */ }
    worker = null;
    if (watch) { clearInterval(watch); watch = 0; }
    return true;
  }
  return { run, releaseIdle, _drop: drop, _hasWorker: () => !!worker };
})();

/** Plik Office z hasłem: opakowanie OLE ze strumieniem „EncryptedPackage”. Zwykły .xls ma to samo opakowanie, ale bez niego.
 * @param {Uint8Array} bytes */
function swbIsEncryptedOffice(bytes) {
  if (bytes[0] !== 0xd0 || bytes[1] !== 0xcf) return false;
  const name = Array.from("EncryptedPackage").flatMap((ch) => [ch.charCodeAt(0), 0]); // nazwa strumienia w UTF-16LE
  for (let i = bytes.indexOf(name[0]); i >= 0; i = bytes.indexOf(name[0], i + 1)) {
    if (name.every((b, k) => bytes[i + k] === b)) return true;
  }
  return false;
}

/** Zaszyfruj bajty hasłem. Rzuca błąd zamiast oddać cokolwiek jawnego.
 * @param {Uint8Array} bytes @param {string} password */
async function swbSeal(bytes, password) {
  const known = swbSealedCopies.get(bytes);
  if (known && known.password === password) return known.sealed;
  const sealed = await swbOfficeCrypt.run("encrypt", bytes, password);
  if (sealed[0] !== 0xd0 || sealed[1] !== 0xcf) throw new Error("office-crypt: wynik nie jest zaszyfrowanym plikiem");
  swbSealedCopies.set(bytes, { password, sealed });
  return sealed;
}

/** Odszyfruj cały plik i sprawdź, czy w środku jest nieuszkodzony ZIP (stary format Standard nie ma własnej sumy kontrolnej).
 * @param {Uint8Array} sealed @param {string} password */
async function swbUnseal(sealed, password) {
  const bytes = await swbOfficeCrypt.run("decrypt", sealed, password);
  try {
    await JSZip.loadAsync(bytes, { checkCRC32: true });
  } catch (e) {
    throw Object.assign(new Error(e?.message), { code: "damaged" });
  }
  swbSealedCopies.set(bytes, { password, sealed });
  return bytes;
}

/** Okno hasła. `open` próbuje otworzyć treść; złe hasło zostawia okno otwarte do kolejnej próby.
 * null = Anuluj albo przerwany `signal` (otwiera się już inny plik); inny błąd (np. uszkodzony plik) zamyka okno i leci dalej.
 * @template T @param {string} message @param {(password: string) => Promise<T>} open @param {AbortSignal} [signal]
 * @returns {Promise<{ password: string, value: T } | null>} */
async function swbAskPassword(message, open, signal) {
  /** @type {{ password: string, value: T } | null} */
  let opened = null;
  /** @type {any} */
  let fatal = null;
  const answer = await appDialog({
    title: t("passwordTitle"),
    message,
    className: "app-dialog-password",
    signal,
    input: {
      type: "password",
      label: t("passwordLabel"),
      validate: async (/** @type {string} */ password) => {
        if (!password) return t("passwordEmpty");
        try {
          opened = { password, value: await open(password) };
        } catch (e) {
          if (e?.code === "wrong-password" || e?.code === "bad-password") return t("passwordWrong");
          fatal = e;
        }
        return "";
      },
    },
    actions: [
      { label: t("passwordOpen"), value: true, kind: "primary" },
      { label: t("dlgCancel"), value: null, kind: "secondary" },
    ],
  });
  if (answer === null) return null;
  if (fatal) throw fatal;
  return opened;
}

/** Przed plikiem, który wyjdzie bez hasła. true = można go zrobić (także zawsze przy pliku bez hasła).
 * @param {boolean} [secret] treść pochodzi z pliku z hasłem, choć otwarty może już być inny (podgląd raportu) */
async function swbConfirmPlainCopy(secret = false) {
  return (!secret && swbFilePassword === null) || appConfirm(t("plainCopyMsg"), { title: t("plainCopyTitle"), okLabel: t("plainCopyOk") });
}

/** Zapamiętanie treści na stałe (widok, sortowanie, profil), którego przy pliku z hasłem nie robimy. true = zatrzymane. */
function swbBlockedByPassword() {
  if (swbFilePassword === null) return false;
  toast(t("passwordNotRemembered"), "info");
  return true;
}

/** Zapisy „na plik i arkusz” (Wpisywanie, Spisywanie), które dla pliku z hasłem zostają tylko w tej karcie przeglądarki.
 * Tajność siedzi w kluczu, bo opóźniony zapis może przyjść już po otwarciu innego pliku.
 * @param {string} sep separator części klucza */
function swbSecretScopes(sep) {
  const mark = `${sep}\u0001haslo`;
  /** @type {Record<string, any>} */
  let memory = {};
  let told = 0;
  return {
    /** Końcówka klucza bieżącego pliku. */
    mark: () => (swbFilePassword === null ? "" : mark),
    /** Dołóż zapisy z pamięci karty; zwykły plik ich nie widzi. @param {Record<string, any>} scopes */
    join: (scopes) => (swbFilePassword === null ? scopes : Object.assign(scopes, memory)),
    /** Wyjmij tajne zapisy z tego, co idzie do localStorage. @param {Record<string, any>} scopes */
    take(scopes) {
      const open = {};
      Object.keys(scopes).forEach((k) => { if (k.endsWith(mark)) memory[k] = scopes[k]; else open[k] = scopes[k]; });
      return open;
    },
    /** @param {string} [key] bez klucza: wszystkie */
    forget(key) { if (key) delete memory[key]; else memory = {}; },
    /** Raz na plik: postęp nie przetrwa zamknięcia karty. */
    tell() {
      if (swbFilePassword === null || told === swbFileId) return;
      told = swbFileId;
      toast(t("passwordScopeNote"), "info");
    },
  };
}

// Dane szkicu jako bajty do zaszyfrowania. JSON gubi daty, Map, Set i NaN, więc każda taka wartość (i każda tablica)
// idzie jako tablica z etykietą na początku; obiekty zostają obiektami.
/** @param {any} data */
function swbPackData(data) {
  const pack = (/** @type {any} */ v) => {
    if (v === undefined) return ["u"];
    if (typeof v === "number" && !Number.isFinite(v)) return ["n", String(v)];
    if (v === null || typeof v !== "object") return v;
    if (v instanceof Date) return ["d", String(v.getTime())];
    if (v instanceof Map) return ["m", ...[...v].map((pair) => pair.map(pack))];
    if (v instanceof Set) return ["s", ...[...v].map(pack)];
    if (Array.isArray(v)) return ["a", ...v.map(pack)];
    return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, pack(x)]));
  };
  return new TextEncoder().encode(JSON.stringify(pack(data)));
}
/** @param {Uint8Array} bytes @returns {any} */
function swbUnpackData(bytes) {
  const unpack = (/** @type {any} */ v) => {
    if (v === null || typeof v !== "object") return v;
    if (!Array.isArray(v)) return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, unpack(x)]));
    const [tag, ...rest] = v;
    if (tag === "u") return undefined;
    if (tag === "n") return Number(rest[0]);
    if (tag === "d") return new Date(Number(rest[0]));
    if (tag === "m") return new Map(rest.map((pair) => /** @type {[any, any]} */ (pair.map(unpack))));
    if (tag === "s") return new Set(rest.map(unpack));
    return rest.map(unpack);
  };
  return unpack(JSON.parse(new TextDecoder().decode(bytes)));
}

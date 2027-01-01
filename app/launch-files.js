// @ts-check
// launch-files.js — otwieranie pliku „z zewnątrz”: Otwórz za pomocą / Udostępnij
// (ten sam mechanizm co w Documents Workbench, 2026-10-31).
//
// Windows / macOS / ChromeOS (zainstalowana aplikacja w Chrome / Edge): manifest.json
// `file_handlers` wpisuje aplikację do „Otwórz za pomocą” dla .xlsx/.xlsm. Plik przychodzi
// przez launchQueue jako UCHWYT — więc „Zapisz” zapisuje prosto do oryginału (po zgodzie
// przeglądarki), tak jak po „Otwórz”. `launch_handler: auto` = na komputerze przeglądarka
// otwiera osobne okno dla każdego pliku, a na telefonie wraca do już otwartego okna; wywołania
// konsumenta launchQueue są dodatkowo szeregowane na wypadek trafienia w istniejące okno.
//
// Android (zainstalowana aplikacja w Chrome): manifest `share_target` = pozycja w menu
// „Udostępnij”. System wysyła plik POST-em na ./share-target; sw.js odkłada go do cache
// i przekierowuje na ./?open=shared — tu go odbieramy (także przez launchQueue targetURL).
// To KOPIA (bez zapisu do oryginału).
//
// iPhone / iPad i Safari: nie obsługują żadnego z tych mechanizmów — kod nic tam nie robi.

const SWB_SHARE_CACHE = "excel-wb-share";
const SWB_SHARE_KEY = "./__shared-file";

// window.handleFile = wersja z drafts.js: sama pyta o porzucenie niezapisanych zmian
/** @param {File} file @param {FileSystemFileHandle | null} [handle] @param {AbortSignal} [signal] */
async function swbOpenExternal(file, handle = null, signal = undefined) {
  if (await window.handleFile(file, handle, { signal })) openDefaultSheet();
}

function swbInitFileLaunch() {
  const open = new URLSearchParams(location.search).get("open");
  let gotFile = false;
  let launchChain = Promise.resolve();
  const enqueue = (fn) => {
    launchChain = launchChain.then(fn, fn);
    return launchChain;
  };
  if ("launchQueue" in window && window.launchQueue && typeof window.launchQueue.setConsumer === "function") {
    window.launchQueue.setConsumer((params) => {
      const targetUrl = params && typeof params.targetURL === "string" ? params.targetURL : "";
      let targetOpen = "";
      if (targetUrl) {
        try { targetOpen = new URL(targetUrl, location.href).searchParams.get("open") || ""; } catch { /* ignore */ }
      }
      const handle = targetOpen === "shared" ? null : (params?.files || []).find((h) => h && h.kind === "file");
      if (!handle && targetOpen !== "shared") {
        if (targetOpen === "file" && !workbook) toast(t("openExternalNoFile"), "warning");
        return;
      }
      if (!handle) {
        if (gotFile) swbOpenStart(); // milczący plik z „Otwórz za pomocą” nie trzyma kolejki
        enqueue(() => swbOpenSharedFile());
        return;
      }
      gotFile = true;
      // Od razu, nie dopiero w kolejce: poprzedni plik przestaje ją trzymać, a plik czekający w kolejce nie przerwie później wybranego.
      const signal = swbOpenStart();
      enqueue(async () => {
        if (signal.aborted) return;
        /** @type {any} */ (window).__swbExternalLaunchPending = true;
        try {
          const busy = setLoading(true, t("loadingFile"), { mode: "file" });
          const file = await swbReadHandle(handle, SWB_OPEN_LIMITS.read, signal).finally(() => endLoading(busy));
          await swbOpenExternal(file, handle, signal);
        } catch (e) {
          if (e?.name === "AbortError") return; // w międzyczasie otwarto coś innego
          if (e?.name === "TimeoutError" || e?.name === "NotReadableError") { swbFileNoAnswer(handle.name, e); return; }
          log(String(e?.message || e), "error");
          toast(t("openExternalFailed"), "error", { details: e?.message });
        } finally {
          /** @type {any} */ (window).__swbExternalLaunchPending = false;
        }
      });
    });
  }
  if (open) history.replaceState(null, "", location.pathname); // odświeżenie strony nie otwiera pliku drugi raz
  // „Otwórz za pomocą” bez pliku (zgłoszenie 2026-11-02, nagranie): Chrome pyta „Otworzyć plik w …?”;
  // gdy zapamięta odmowę albo okno pytania zniknie, uruchamia aplikację z ?open=file, ale BEZ pliku —
  // był pusty ekran bez słowa. Teraz po chwili mówimy, co się stało i jak to naprawić.
  if (open === "file") {
    setTimeout(() => { if (!gotFile && !workbook) toast(t("openExternalNoFile"), "warning"); }, 4000);
  }
  if (open === "shared") enqueue(() => swbOpenSharedFile());
}

async function swbOpenSharedFile() {
  if (!("caches" in window)) return;
  /** @type {any} */ (window).__swbExternalLaunchPending = true;
  try {
    const res = await swbWithin(caches.open(SWB_SHARE_CACHE).then((cache) => cache.match(SWB_SHARE_KEY)), SWB_OPEN_LIMITS.store);
    if (!res) return;
    const name = decodeURIComponent(res.headers.get("X-File-Name") || "") || "arkusz.xlsx";
    const blob = await swbWithin(res.blob(), SWB_OPEN_LIMITS.store);
    caches.delete(SWB_SHARE_CACHE).catch(() => {}); // sprzątanie: plik już mamy, nie czekamy
    const signal = swbOpenStart(); // nowszy plik zamyka też pytanie o ten
    // Udostępnienie przychodzi POST-em, który może wysłać też dowolna strona (formularz z plikiem),
    // a service worker nie odróżni go od systemowego „Udostępnij” — bez pytania obca strona
    // otwierała w aplikacji swój plik pod dowolną nazwą (audyt bezpieczeństwa 6.11).
    if (!(await appConfirm(t("openSharedConfirm", { name }), { title: t("openSharedTitle"), okLabel: t("openSharedOk"), signal }))) return;
    await swbOpenExternal(new File([blob], name, { type: blob.type || XLSX_MIME }), null, signal);
  } catch (e) {
    log(String(e?.message || e), "error");
    toast(t("openExternalFailed"), "error", { details: e?.message });
  } finally {
    /** @type {any} */ (window).__swbExternalLaunchPending = false;
  }
}

// Po DOMContentLoaded: drafts.js podmienia wtedy handleFile (pytanie o niezapisane zmiany, szkic).
if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", swbInitFileLaunch);
else swbInitFileLaunch();

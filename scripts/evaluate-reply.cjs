// @ts-check
// evaluate-reply.cjs — page.evaluate() nie gubi odpowiedzi spełnionej obietnicy.
//
// Chrome (148) po spełnieniu obietnicy odpowiada testowi dopiero po mikrozadaniach. Gdy praca w tle zdąży wtedy
// uruchomić sprzątanie pamięci, zamiast wyniku przychodzi „Promise was collected”, a Playwright pisze „Execution context
// was destroyed, most likely because of a navigation” — choć strona stoi, a czynność się skończyła. Zdarza się też na
// pustej stronie (scripts/ci/evaluate-reply.mjs). W aplikacji trafiało w wczytywanie dokumentu, bo zaraz przed jego końcem
// rusza odczyt metadanych. Wynik oddajemy więc w osobnym zadaniu, gdy kolejka mikrozadań jest pusta.
// To nie powtórka ani dłuższe czekanie: obietnica porzucona, odrzucona i prawdziwe przeładowanie dalej dają błąd.
const vm = require("node:vm");
const pw = require("playwright");

// MessageChannel, nie setTimeout: karta w tle go nie spowalnia, a sztuczny zegar testu nie zatrzymuje
const settle = `(r) => !r || typeof r.then !== "function" ? r : new Promise((ok, no) => {
  const later = (f) => (v) => { const c = new MessageChannel(); c.port1.onmessage = () => { c.port1.close(); f(v); }; c.port2.postMessage(0); };
  r.then(later(ok), later(no));
})`;
const isExpression = (/** @type {string} */ code) => { try { new vm.Script(`(${code}\n)`); return true; } catch { return false; } };

/** @param {any} frame */
function patch(frame) {
  const proto = Object.getPrototypeOf(frame);
  if (proto.__dwbReply) return;
  proto.__dwbReply = true;
  const orig = proto.evaluate; // page.evaluate idzie przez ramkę główną
  proto.evaluate = function (/** @type {any} */ fn, /** @type {any[]} */ ...arg) {
    const code = String(fn);
    if (!isExpression(code)) return orig.call(this, fn, ...arg); // kilka instrukcji w tekście: bez zmian
    if (typeof fn !== "function") return orig.call(this, `(${settle})(${code}\n)`, ...arg);
    const wrapped = () => {};
    wrapped.toString = () => `(a) => (${settle})((${code}\n)(a))`;
    return orig.call(this, wrapped, ...arg);
  };
}

/** @param {any} owner przeglądarka albo kontekst */
function watch(owner) {
  for (const name of ["newContext", "newPage"]) {
    if (!owner[name]) continue;
    const orig = owner[name].bind(owner);
    owner[name] = async (/** @type {any[]} */ ...a) => {
      const made = await orig(...a);
      if (name === "newPage") patch(made.mainFrame());
      else watch(made);
      return made;
    };
  }
  return owner;
}

for (const type of /** @type {any[]} */ ([pw.chromium, pw.webkit, pw.firefox])) {
  if (type.__dwbReply) continue;
  type.__dwbReply = true;
  const launch = type.launch.bind(type);
  type.launch = async (/** @type {any[]} */ ...a) => watch(await launch(...a));
  const persistent = type.launchPersistentContext.bind(type);
  type.launchPersistentContext = async (/** @type {any[]} */ ...a) => {
    const c = watch(await persistent(...a));
    if (c.pages()[0]) patch(c.pages()[0].mainFrame());
    return c;
  };
}

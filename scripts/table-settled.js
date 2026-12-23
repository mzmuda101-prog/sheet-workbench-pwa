// table-settled.js — czekanie, aż tabela jest wczytana i NARYSOWANA (3 spokojne klatki), zamiast stałej liczby milisekund.
// Na zapchanym serwerze klatka przychodzi nawet 2 s później, a z nią wiersze, zaznaczenie i miejsce uchwytu wypełniania.
// Tylko PATRZY: niczego nie uruchamia (swbFormulaWhenIdle samo odpala zaległe przeliczenie, więc naprawiałoby aplikację przed sprawdzeniem).
module.exports = (page) => page.evaluate(async () => {
  const busy = () => (document.body.getAttribute("aria-busy") === "true" && "trwa wczytywanie")
    || (document.documentElement.classList.contains("vt-scene") && "trwa przejście widoku")
    || (_viewRefreshRaf && "tabela czeka na odświeżenie")
    || (swbSheetOpsUi.isBusy() && "trwa operacja na pliku")
    || ((fcPending || fcForce || fcForceAll) && "formuły czekają na przeliczenie, którego nikt nie uruchomił")
    || (fcWasmInFlight && "formuły liczą się w tle")
    || (typeof swbHeldRedraw !== "undefined" && swbHeldRedraw && !activeCellEditor && "rysowanie tabeli odłożone na czas pisania albo kliknięcia");
  const end = performance.now() + 25000;
  let calm = 0, since = performance.now();
  while (calm < 3 || performance.now() - since < 60) {
    if (performance.now() > end) throw new Error(`tabela nie uspokoiła się w 25 s: ${busy() || "klatki nie przychodzą"}`);
    await new Promise((r) => requestAnimationFrame(r));
    if (busy()) { calm = 0; since = performance.now(); } else calm++;
  }
});

// page-clock.js — czas strony pod kontrolą testu (page.clock z Playwrighta).
//
// Testy koła sprawdzają progi czasowe (220 ms na szybki ruch, 400 ms na podpowiedź, 600 ms na znak). Na zegarze
// komputera kilka poleceń myszy trwa w tłoku dłużej niż próg i aplikacja słusznie robi co innego, niż test zakładał.
// Tu zegar stoi: między poleceniami testu mija 0 ms, a step(page, 120) to zawsze dokładnie 120 ms dla aplikacji.
// Przejścia CSS idą prawdziwym czasem, więc step() czeka, aż się skończą (pomiar w pół ruchu był drugą przyczyną wpadek).

// Najdłuższy ruch w kole ma ok. 230 ms. Oceniamy czas ZAPISANY w stylach, więc wynik nie zależy od tłoku na serwerze.
const MAX_MOTION_MS = 320;

/** Zatrzymaj zegar wczytanej strony. */
async function hold(page) {
  await page.clock.install({ time: await page.evaluate(() => Date.now()) });
  await page.clock.pauseAt(await page.evaluate(() => Date.now() + 1000)); // skok do przodu: wcześniej się nie da
  await page.evaluate((max) => {
    window.__slowMotion = [];
    const note = (/** @type {Event} */ e) => /** @type {Element} */ (e.target).getAnimations().forEach((a) => {
      const ms = Number(a.effect?.getComputedTiming().endTime);
      if (ms > max) window.__slowMotion.push({ el: /** @type {Element} */ (e.target), what: `${/** @type {any} */ (a).transitionProperty || /** @type {any} */ (a).animationName} ${ms} ms` });
    });
    document.addEventListener("transitionrun", note, true);
    document.addEventListener("animationstart", note, true);
  }, MAX_MOTION_MS);
}

/** Poczekaj na koniec przejść CSS w elementach `sel`. Zbyt długi ruch to porażka, a nie dłuższe czekanie. */
async function still(page, sel) {
  await page.waitForFunction((q) => !document.getAnimations().some((a) => a.playState === "running"
    && /** @type {KeyframeEffect} */ (a.effect).target?.closest(q)), sel, { timeout: 10000 });
  const slow = await page.evaluate((q) => window.__slowMotion.filter((x) => x.el.closest(q)).map((x) => `${x.el.getAttribute("class")}: ${x.what}`), sel);
  if (slow.length) throw new Error(`ruch trwa dłużej niż ${MAX_MOTION_MS} ms: ${[...new Set(slow)].join("; ")}`);
}

/** Upływ `ms` milisekund: aplikacja dostaje swoje zegary i klatki, potem kończą się przejścia. */
async function step(page, ms, sel) {
  await page.clock.runFor(ms);
  await still(page, sel);
}

module.exports = { hold, still, step };

// page-clock.js — czas strony pod kontrolą testu (page.clock z Playwrighta).
//
// Testy koła sprawdzają progi czasowe (220 ms na szybki ruch, 400 ms na podpowiedź, 600 ms na znak). Na zegarze
// komputera kilka poleceń myszy trwa w tłoku dłużej niż próg i aplikacja słusznie robi co innego, niż test zakładał.
// Tu zegar stoi: między poleceniami testu mija 0 ms, a step(page, 120) to zawsze dokładnie 120 ms dla aplikacji.
// Przejścia CSS idą prawdziwym czasem, więc step() czeka, aż się skończą (pomiar w pół ruchu był drugą przyczyną wpadek).

/** Zatrzymaj zegar wczytanej strony. */
async function hold(page) {
  await page.clock.install({ time: await page.evaluate(() => Date.now()) });
  await page.clock.pauseAt(await page.evaluate(() => Date.now() + 1000)); // skok do przodu: wcześniej się nie da
}

/** Poczekaj na koniec przejść CSS w elementach `sel`. */
async function still(page, sel) {
  await page.waitForFunction((q) => !document.getAnimations().some((a) => a.playState === "running"
    && /** @type {KeyframeEffect} */ (a.effect).target?.closest(q)), sel, { timeout: 10000 });
}

/** Upływ `ms` milisekund: aplikacja dostaje swoje zegary i klatki, potem kończą się przejścia. */
async function step(page, ms, sel) {
  await page.clock.runFor(ms);
  await still(page, sel);
}

module.exports = { hold, still, step };

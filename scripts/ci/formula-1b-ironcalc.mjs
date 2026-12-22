// Bramka CI dla Etapu 1b (Wariant 1B): hybrydowy silnik formuł (JS + leniwy Worker WASM IronCalc)
// w Chromium, WebKit/Safari oraz w trybie offline PWA (Service Worker).
import { runEach } from "../ci-run.mjs";

runEach("scripts/formula-1b-ironcalc-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { OFFLINE: "1" }]);

// Dymki palcem, myszą i klawiaturą (wspólny moduł app/toast-stack.js): Chromium i WebKit.
import { runEach } from "../ci-run.mjs";

runEach("scripts/toast-gesture-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);

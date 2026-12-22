// Filtry, szukanie i sumy mówią prawdę i nie znikają podczas pracy: Chromium, WebKit, WebKit 390 px.
import { runEach } from "../ci-run.mjs";

runEach("scripts/filter-truth-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);

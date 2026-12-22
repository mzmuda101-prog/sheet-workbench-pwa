// Bramka CI dla importu CSV/TSV: Chromium desktop, WebKit desktop, WebKit 390 px.
import { runEach } from "../ci-run.mjs";

runEach("scripts/csv-import-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);

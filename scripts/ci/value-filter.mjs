// „Filtruj wartości…” z menu nagłówka kolumny: Chromium, WebKit, WebKit 390 px.
import { runEach } from "../ci-run.mjs";

runEach("scripts/value-filter-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);

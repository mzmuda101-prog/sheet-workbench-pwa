// Daty, okresy i cały wiersz w panelu „Reguły kolorów”: Chromium, WebKit 390 px i iPad pionowo (scripts/cf-rules-rows-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/cf-rules-rows-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit", MOBILE: "1" }, { ENGINE: "webkit", TABLET: "1" }]);

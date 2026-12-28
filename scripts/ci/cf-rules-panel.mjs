// Panel „Reguły kolorów”: dodanie, zmiana, usunięcie, Cofnij i Ponów, filtr, scalenia, drugi arkusz, szkic, CSV, .ods i .xlsb: Chromium, WebKit 390 px i iPad pionowo.
import { runEach } from "../ci-run.mjs";
runEach("scripts/cf-rules-panel-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit", MOBILE: "1" }, { ENGINE: "webkit", TABLET: "1" }]);

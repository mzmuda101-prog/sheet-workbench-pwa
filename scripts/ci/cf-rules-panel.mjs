// Panel „Reguły kolorów”: dodanie, zmiana, usunięcie, Cofnij i Ponów, filtr, scalenia, drugi arkusz, szkic, CSV: Chromium i WebKit 390 px.
import { runEach } from "../ci-run.mjs";
runEach("scripts/cf-rules-panel-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit", MOBILE: "1" }]);

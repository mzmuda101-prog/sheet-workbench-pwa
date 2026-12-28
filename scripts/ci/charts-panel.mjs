// Panel „Wykresy”: sześć typów, zmiana komórki i formuły, zapis WASM i JSZip, usuwanie, Cofnij, filtr, szkic, CSV: Chromium, WebKit 390 px i iPad pionowo.
import { runEach } from "../ci-run.mjs";
runEach("scripts/charts-panel-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit", MOBILE: "1" }, { ENGINE: "webkit", TABLET: "1" }]);

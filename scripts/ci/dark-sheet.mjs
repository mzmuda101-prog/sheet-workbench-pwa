// Ciemny motyw: arkusz jak w jasnym — Chromium na komputerze i WebKit na telefonie (scripts/dark-sheet-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/dark-sheet-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit", MOBILE: "1" }]);

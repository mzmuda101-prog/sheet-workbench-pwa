// Żaden znak z klawiatury nie ginie i nie trafia do innej komórki — scripts/typing-safe-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/typing-safe-playwright.js", [{ ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);

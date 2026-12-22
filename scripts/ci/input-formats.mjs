// Wpisywanie i formaty jak w Excelu: Chromium i WebKit (scripts/input-formats-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/input-formats-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);

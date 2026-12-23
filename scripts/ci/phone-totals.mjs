// Sumy na dolnym pasku telefonu (Σ): scripts/phone-totals-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/phone-totals-playwright.js", [{ ENGINE: "webkit" }, { ENGINE: "chromium" }]);

// Część 1 z 2: godziny w pasku i sumach, SUMY.CZĘŚCIOWE po filtrze. Cztery kroki (2 części, 2 przeglądarki), bo razem w tłoku CI WebKit nie mieścił się w limicie czasu.
import { runEach } from "../ci-run.mjs";

runEach("scripts/godziny-sumy-playwright.js", [{ ENGINE: "chromium", PART: "1" }]);

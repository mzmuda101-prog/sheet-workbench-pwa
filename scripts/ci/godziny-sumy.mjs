// Godziny w pasku i sumach, SUMY.CZĘŚCIOWE po filtrze, widok po Cofnij, szkic po „Przywróć”: Chromium i WebKit.
import { runEach } from "../ci-run.mjs";

runEach("scripts/godziny-sumy-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);

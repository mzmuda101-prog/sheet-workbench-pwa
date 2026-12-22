// Bezpieczny dotyk na iPhonie i iPadzie: Chromium i WebKit (scripts/touch-safety-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/touch-safety-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);

// Spisywanie: „Cofnij ostatni” (scripts/transcribe-undo-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/transcribe-undo-playwright.js", [{ ENGINE: "chromium" }, { MOBILE: "1" }]);

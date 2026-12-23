// Pasek telefonu przy Cofnij, uchwyt wypełniania przy przebudowie i ślady po przerwanym wpisie (scripts/edit-leftovers-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/edit-leftovers-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);

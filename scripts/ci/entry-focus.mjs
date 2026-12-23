// Wpis i zaznaczenie trafiają we wskazaną komórkę: skok przy scaleniach, sortowanie, filtr, blokada, Cofnij, Esc — scripts/entry-focus-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/entry-focus-playwright.js", [{ ENGINE: "chromium", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "1" }]);

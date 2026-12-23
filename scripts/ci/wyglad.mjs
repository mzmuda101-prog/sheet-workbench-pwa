// Zmierzone nierówności wyglądu (marginesy, środki, rogi, stary tekst przy edycji): scripts/wyglad-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/wyglad-playwright.js", [{ ENGINE: "webkit" }, { ENGINE: "chromium" }]);

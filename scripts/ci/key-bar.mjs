// Pasek cyfr i operatorów nad klawiaturą telefonu, także na wymiarach z Safari na iPhonie — scripts/key-bar-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/key-bar-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);

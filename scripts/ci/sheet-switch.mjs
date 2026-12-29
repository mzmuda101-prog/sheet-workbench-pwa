// Karta innego arkusza pokazuje jego dane i kolory, także przy tych samych nagłówkach (scripts/sheet-switch-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/sheet-switch-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "chromium", VIRT: "0" }]);

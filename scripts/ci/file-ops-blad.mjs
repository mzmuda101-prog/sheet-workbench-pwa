// Nieudane wczytanie przy Cofnij, Ponów i operacjach niczego nie zmienia — scripts/file-ops-safety-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/file-ops-safety-playwright.js", [{ ENGINE: "chromium", PART: "blad" }, { ENGINE: "webkit", PART: "blad" }]);

// Reguły kolorów po wstawieniu, usunięciu i przeniesieniu kolumny oraz po Cofnij, w aplikacji: Chromium i WebKit 390 px.
import { runEach } from "../ci-run.mjs";
runEach("scripts/cf-rules-move-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit", MOBILE: "1" }]);

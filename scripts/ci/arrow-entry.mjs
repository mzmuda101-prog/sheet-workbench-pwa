// Strzałka po wpisaniu nowej treści zapisuje ją i przechodzi dalej, jak w Excelu — scripts/arrow-entry-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/arrow-entry-playwright.js", [{ ENGINE: "chromium", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "1" }]);

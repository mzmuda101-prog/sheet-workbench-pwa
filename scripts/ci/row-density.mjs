// Gęstość wierszy zmienia wysokości także w pliku z własnymi wysokościami i nie rusza pliku — scripts/row-density-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/row-density-playwright.js", [{ ENGINE: "chromium", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "1" }]);

// Żaden znak z klawiatury nie ginie i nie trafia do innej komórki — scripts/typing-safe-playwright.js.
// Silnik, widok i zakres podane wprost: zmienne z powłoki (np. TYLKO=serie z próby ręcznej) nie mogą skrócić bramki.
import { runEach } from "../ci-run.mjs";
runEach("scripts/typing-safe-playwright.js", [{ ENGINE: "webkit", MOBILE: "", TYLKO: "" }, { ENGINE: "webkit", MOBILE: "1", TYLKO: "" }]);

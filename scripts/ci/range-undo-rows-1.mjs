// Cofnij i Ponów wpisów sprzed wstawienia i usunięcia wiersza, część 1 z 2 — scripts/range-undo-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/range-undo-playwright.js", [{ ENGINE: "chromium", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "1" }].map((env) => ({ ...env, PART: "cofnij-1" })));

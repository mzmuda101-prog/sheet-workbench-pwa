// Zaznaczenie zakresu nie ginie: przeciąganie przy blokadzie kolumn i zakres na scaleniu — scripts/range-undo-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/range-undo-playwright.js", [{ ENGINE: "chromium", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "1" }].map((env) => ({ ...env, PART: "zakres" })));

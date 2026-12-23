// Zaznaczenie zakresu i historia wpisów nie giną: blokada kolumn, scalenia, wstawianie i usuwanie wierszy — scripts/range-undo-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/range-undo-playwright.js", [{ ENGINE: "chromium", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "1" }]);

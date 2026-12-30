// Edycja wykresu w panelu, wykresy w Raporcie i PDF, zmiana nazwy i usunięcie arkusza z Cofnij: Chromium, WebKit 390 px i iPad pionowo.
import { runEach } from "../ci-run.mjs";
runEach("scripts/charts-edit-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit", MOBILE: "1" }, { ENGINE: "webkit", TABLET: "1" }]);

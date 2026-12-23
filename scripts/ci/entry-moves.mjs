// Wpisywanie z mniejszą liczbą ruchów: szybkość i świeża tabela, literówki przy Wydaj, przeniesienie ustawień, dymki
// (scripts/entry-safety-playwright.js, części T, V–X; F na telefonie: data bez roku). Zostawiona data: entry-dates.mjs.
import { runEach } from "../ci-run.mjs";
runEach("scripts/entry-safety-playwright.js", [{ ENGINE: "chromium", ONLY: "T,V,W,X" }, { MOBILE: "1", ONLY: "F,T,V,W,X" }]);

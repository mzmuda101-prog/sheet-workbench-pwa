// Wpisywanie z mniejszą liczbą ruchów: szybkość i świeża tabela, zostawiona data, literówki przy Wydaj, przeniesienie
// ustawień, dymki (scripts/entry-safety-playwright.js, części T–X; F na telefonie: data bez roku).
import { runEach } from "../ci-run.mjs";
runEach("scripts/entry-safety-playwright.js", [{ ENGINE: "chromium", ONLY: "T,U,V,W,X" }, { MOBILE: "1", ONLY: "F,T,U,V,W,X" }]);

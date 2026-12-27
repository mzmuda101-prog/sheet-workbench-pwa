// Kolory reguł w dużej tabeli po przewinięciu, wpisie, Cofnij, wklejeniu, filtrze i nowym wierszu: Chromium, WebKit, WebKit 390 px.
import { runEach } from "../ci-run.mjs";
runEach("scripts/cf-fresh-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);

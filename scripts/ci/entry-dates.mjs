// Daty we Wpisywaniu: zostawiona data, północ przy otwartej karcie i Nowy Rok (scripts/entry-safety-playwright.js, części U, Y, Z).
import { runEach } from "../ci-run.mjs";
runEach("scripts/entry-safety-playwright.js", [{ ENGINE: "chromium", ONLY: "U,Y,Z" }, { MOBILE: "1", ONLY: "U,Y,Z" }]);

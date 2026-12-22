// Wpisywanie: właściwy wiersz, daty, niedokończone kartki (scripts/entry-safety-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/entry-safety-playwright.js", [{ ENGINE: "chromium" }, { MOBILE: "1", ONLY: "A,L,N,R,S" }]);

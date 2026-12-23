// Wpisywanie: właściwy wiersz, daty, niedokończone kartki, telefon (WebKit).
import { runEach } from "../ci-run.mjs";
runEach("scripts/entry-safety-playwright.js", [{ MOBILE: "1", ONLY: "A,L,N,R,S" }]);

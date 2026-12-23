// Wpisywanie: właściwy wiersz, daty, niedokończone kartki, komputer, części O–S.
import { runEach } from "../ci-run.mjs";
runEach("scripts/entry-safety-playwright.js", [{ ENGINE: "chromium", ONLY: "O,P,Q,R,S" }]);

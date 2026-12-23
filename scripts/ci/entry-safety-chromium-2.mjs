// Wpisywanie: właściwy wiersz, daty, niedokończone kartki, komputer, części G–N.
import { runEach } from "../ci-run.mjs";
runEach("scripts/entry-safety-playwright.js", [{ ENGINE: "chromium", ONLY: "G,H,I,J,K,L,M,N" }]);

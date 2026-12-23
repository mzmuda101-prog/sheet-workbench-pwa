// Wpisywanie: właściwy wiersz, daty, niedokończone kartki (scripts/entry-safety-playwright.js), komputer, części A–F. Cztery kroki, bo jeden trwał 4–6 min i wyznaczał czas całej bramki; T–X w entry-moves.mjs.
import { runEach } from "../ci-run.mjs";
runEach("scripts/entry-safety-playwright.js", [{ ENGINE: "chromium", ONLY: "A,B,C,D,E,F" }]);

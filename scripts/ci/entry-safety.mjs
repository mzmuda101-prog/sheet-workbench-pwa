// Wpisywanie: właściwy wiersz, daty, niedokończone kartki (scripts/entry-safety-playwright.js, części A–S; T–X w entry-moves.mjs).
import { runEach } from "../ci-run.mjs";
runEach("scripts/entry-safety-playwright.js", [{ ENGINE: "chromium", ONLY: "A,B,C,D,E,F,G,H,I,J,K,L,M,N,O,P,Q,R,S" }, { MOBILE: "1", ONLY: "A,L,N,R,S" }]);

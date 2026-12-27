// Reguły kolorów bez przeglądarki: progi, zmiana danych, 10 i 500 tys. komórek (scripts/cf-rules-test.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/cf-rules-test.js", [{}]);

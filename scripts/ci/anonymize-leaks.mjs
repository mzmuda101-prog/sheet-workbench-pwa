// Kontrola śladów po anonimizacji: każde miejsce w pliku, w którym mogły zostać dane (scripts/anonymize-leaks-test.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/anonymize-leaks-test.js", [{}]);

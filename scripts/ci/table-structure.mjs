// Rozpoznanie budowy tabeli na stałym zestawie tabel, bez przeglądarki (scripts/table-structure-test.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/table-structure-test.js", [{}]);

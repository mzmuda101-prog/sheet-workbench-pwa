// Wykresy w pliku: odczyt, dodawanie i usuwanie, jeden <drawing>, złożone bajt w bajt, WASM = JSZip, walidator Office (scripts/charts-file-test.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/charts-file-test.js", [{}]);

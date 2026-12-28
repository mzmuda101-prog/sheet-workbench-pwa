// Dane i rysunek wykresu bez przeglądarki: wartości jak w Excelu, serie z zaznaczenia, brzegi, 200 tys. wierszy (scripts/charts-draw-test.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/charts-draw-test.js", [{}]);

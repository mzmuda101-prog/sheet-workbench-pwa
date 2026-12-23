// Panele i sumy: błąd to nie zero, bez szumu, świeże i liczone tylko, gdy je widać (scripts/analysis-truth-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/analysis-truth-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);

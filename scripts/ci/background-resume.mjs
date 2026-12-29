// Powrót z tła na iPhonie i Androidzie (intro 12 h, ciche wznowienie sesji, zwalnianie workerów) — scripts/background-resume-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/background-resume-playwright.js", [{}, { ENGINE: "webkit" }]);

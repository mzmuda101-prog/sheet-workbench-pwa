// Stany otwarte/zamknięte przycisków menu i paneli: komputer (Chromium) i telefon 390 px (WebKit).
import { runEach } from "../ci-run.mjs";
runEach("scripts/open-state-playwright.js", [{}]);

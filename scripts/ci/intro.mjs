// Film powitalny, który się zaciął, nie przytrzymuje gotowej aplikacji — scripts/intro-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/intro-playwright.js", [{}, { ENGINE: "webkit" }]);

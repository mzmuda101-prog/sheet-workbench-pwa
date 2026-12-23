// Zakres obejmuje całe scalenie, a wpis pod scaleniem nie znika po cichu — scripts/tab-merge-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/tab-merge-playwright.js", ["zakres", "wpis"].flatMap((PART) => [{ ENGINE: "chromium", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "1" }].map((env) => ({ ...env, PART }))));

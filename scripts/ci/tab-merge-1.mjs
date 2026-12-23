// Tab na zaznaczonej komórce idzie do komórki obok, a Esc i Tab wychodzi z tabeli — scripts/tab-merge-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/tab-merge-playwright.js", ["tab"].flatMap((PART) => [{ ENGINE: "chromium", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "" }, { ENGINE: "webkit", MOBILE: "1" }].map((env) => ({ ...env, PART }))));

// Formuły zależne od AGREGUJ i TEKST, gdy skoroszyt liczy się w tle — scripts/formula-worker-chain-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/formula-worker-chain-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);

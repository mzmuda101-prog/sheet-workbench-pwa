// ux-contract w WebKit (Safari) — wcześniej poza bramką, bo padał tylko na Ubuntu.
import { runEach } from "../ci-run.mjs";

runEach("scripts/ux-contract-playwright.js", [{ ENGINE: "webkit" }]);

// Bramka CI: regresja znikającej tabeli (.vr-spacer) przy szybkim przewijaniu 563×33
// w WebKit (Safari) i Chromium przy zoomie 100% i 110% oraz brak zbędnego startu IronCalc na otwarciu.
import { runEach } from "../ci-run.mjs";

runEach("scripts/virt-scroll-blank-safari-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);

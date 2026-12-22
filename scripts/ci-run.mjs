// ci-run.mjs — wspólny start testów przeglądarkowych z scripts/ci/ (jeden skrypt, kilka przeglądarek po kolei).
//
// WEBKIT_SKIA_ENABLE_CPU_RENDERING: na serwerze CI nie ma karty graficznej, więc WebKit na Linuksie udawał ją procesorem
// i samo malowanie animacji zajmowało wszystkie rdzenie (filter-truth: 104 s zamiast 41 s, reszta testów stała w kolejce).
// Zmienna wybiera malowanie wprost procesorem; strona, animacje i kod aplikacji są te same. Na Macu nic nie robi.
import { spawnSync } from "node:child_process";

/** Uruchom `script` dla każdego zestawu zmiennych (wszystkie, także gdy któryś padnie) i zakończ proces wynikiem. */
export function runEach(script, envs) {
  const codes = envs.map((env) => spawnSync("node", [script], { stdio: "inherit", env: { ...process.env, WEBKIT_SKIA_ENABLE_CPU_RENDERING: "1", ...env } }).status);
  process.exit(codes.every((c) => c === 0) ? 0 : 1);
}

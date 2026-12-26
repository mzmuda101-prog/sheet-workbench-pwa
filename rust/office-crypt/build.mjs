#!/usr/bin/env node
// Kompiluje klocek do office-crypt.wasm obok tego pliku. Wymaga cargo (wasm32-unknown-unknown) i wasm-opt.
// Gotowy .wasm jest w repo, więc `npm run build` i testy nie potrzebują Rusta.
import { execFileSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import { homedir } from "node:os";
import path from "node:path";

const dir = path.dirname(fileURLToPath(import.meta.url));
const out = path.join(dir, "office-crypt.wasm");
const cargoHome = process.env.CARGO_HOME || path.join(homedir(), ".cargo");
// remap: bez tego ścieżki z tego komputera (nazwa użytkownika) trafiają do komunikatów w .wasm
const flags = ['--cfg=getrandom_backend="custom"', `--remap-path-prefix=${cargoHome}=/cargo`, `--remap-path-prefix=${dir}=/office-crypt`];

execFileSync("cargo", ["build", "--release", "--locked", "-j", "2", "--target", "wasm32-unknown-unknown"], {
  cwd: dir, stdio: "inherit",
  env: { ...process.env, CARGO_ENCODED_RUSTFLAGS: flags.join("\x1f") },
});
execFileSync("wasm-opt", ["-O3", "--enable-bulk-memory", "--enable-nontrapping-float-to-int", "--enable-sign-ext", "--enable-mutable-globals",
  path.join(dir, "target/wasm32-unknown-unknown/release/office_crypt.wasm"), "-o", out], { stdio: "inherit" });

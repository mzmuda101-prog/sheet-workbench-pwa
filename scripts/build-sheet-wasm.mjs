// @ts-check
// Kompiluje rust/sheet-core -> app/wasm/sheet-core.wasm (z SIMD128 + wasm-opt -O3).
// Uruchom: node scripts/build-sheet-wasm.mjs
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import zlib from "node:zlib";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
const crateDir = path.join(root, "rust", "sheet-core");
const outDir = path.join(root, "app", "wasm");
const outWasm = path.join(outDir, "sheet-core.wasm");

const cargoBin = path.join(process.env.HOME || "", ".cargo", "bin");
const baseEnv = {
  ...process.env,
  PATH: `${cargoBin}:${process.env.PATH || ""}`,
  CARGO_HTTP_MULTIPLEXING: "false",
};
const wasmEnv = {
  ...baseEnv,
  RUSTFLAGS: "-C target-feature=+simd128",
};

console.log("1) cargo test (natywne testy Rusta)...");
execFileSync("cargo", ["test", "--manifest-path", path.join(crateDir, "Cargo.toml")], {
  stdio: "inherit",
  env: baseEnv,
});

console.log("2) cargo build --release --target wasm32-unknown-unknown...");
execFileSync(
  "cargo",
  ["build", "--release", "--target", "wasm32-unknown-unknown", "--manifest-path", path.join(crateDir, "Cargo.toml")],
  { stdio: "inherit", env: wasmEnv },
);

const rawWasm = path.join(crateDir, "target", "wasm32-unknown-unknown", "release", "sheet_core.wasm");
fs.mkdirSync(outDir, { recursive: true });

let optimized = false;
try {
  console.log("3) wasm-opt -O3 --enable-simd --enable-bulk-memory --enable-nontrapping-float-to-int --enable-sign-ext...");
  execFileSync(
    "wasm-opt",
    [
      "-O3",
      "--enable-simd",
      "--enable-bulk-memory",
      "--enable-nontrapping-float-to-int",
      "--enable-sign-ext",
      "--strip-debug",
      rawWasm,
      "-o",
      outWasm,
    ],
    { stdio: "inherit", env: baseEnv },
  );
  optimized = true;
} catch {
  console.warn("wasm-opt niedostępny — kopiuję bezpośrednio wynik cargo.");
  fs.copyFileSync(rawWasm, outWasm);
}

const bytes = fs.readFileSync(outWasm);
const gz = zlib.gzipSync(bytes, { level: 9 });
console.log(
  `\nGotowe: ${path.relative(root, outWasm)} (${(bytes.length / 1024).toFixed(1)} KB surowy, ${(gz.length / 1024).toFixed(1)} KB gzip${optimized ? ", po wasm-opt" : ""})`,
);

// @ts-check
// Buduje produkcyjny moduł rust/sheet-formula -> app/wasm/sheet-formula.wasm.
// Usuwa zbędne metadane wasm-bindgen (__wasm_bindgen_unstable, __wbindgen_describe_*)
// i uruchamia wasm-opt -Oz (jeśli dostępny) -> ~1 262 KB surowy / ~335 KB brotli.
// Uruchom: npm run build:wasm:formula
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import zlib from "node:zlib";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const CRATE_DIR = path.join(ROOT, "rust", "sheet-formula");
const OUT_DIR = path.join(ROOT, "app", "wasm");
const OUT_WASM = path.join(OUT_DIR, "sheet-formula.wasm");

const cargoBin = path.join(process.env.HOME || "", ".cargo", "bin");
const baseEnv = {
  ...process.env,
  PATH: `${cargoBin}:/opt/homebrew/bin:${process.env.PATH || ""}`,
  CARGO_HTTP_MULTIPLEXING: "false",
};

function readUleb(buf, pos) {
  let result = 0;
  let shift = 0;
  let p = pos;
  for (;;) {
    const b = buf[p++];
    result |= (b & 0x7f) << shift;
    if ((b & 0x80) === 0) return [result >>> 0, p];
    shift += 7;
  }
}

function writeUleb(val) {
  const out = [];
  let v = val >>> 0;
  do {
    let b = v & 0x7f;
    v >>>= 7;
    if (v !== 0) b |= 0x80;
    out.push(b);
  } while (v !== 0);
  return Buffer.from(out);
}

/**
 * Usuwa sekcje custom `__wasm_bindgen_unstable` / `producers` / `name` oraz eksporty
 * `__wbindgen_describe_*` / `__wbg_jspi_*`, dzięki czemu `wasm-opt -Oz` usuwa martwy kod js-sys.
 * @param {Buffer} wasm
 */
function stripWasmBindgenMetadata(wasm) {
  if (wasm.length < 8 || wasm.readUInt32BE(0) !== 0x0061736d) {
    throw new Error("Niepoprawny nagłówek WASM");
  }
  const chunks = [wasm.subarray(0, 8)];
  let pos = 8;
  const td = new TextDecoder("utf-8");

  while (pos < wasm.length) {
    const id = wasm[pos++];
    const [secLen, bodyStart] = readUleb(wasm, pos);
    const bodyEnd = bodyStart + secLen;
    const body = wasm.subarray(bodyStart, bodyEnd);
    pos = bodyEnd;

    if (id === 0) {
      const [nameLen, nameStart] = readUleb(body, 0);
      const name = td.decode(body.subarray(nameStart, nameStart + nameLen));
      if (name === "__wasm_bindgen_unstable" || name === "producers" || name === "name") {
        continue;
      }
      chunks.push(Buffer.from([id]), writeUleb(secLen), body);
      continue;
    }

    if (id === 7) {
      const [count, p0] = readUleb(body, 0);
      let p = p0;
      const kept = [];
      for (let i = 0; i < count; i++) {
        const entryStart = p;
        const [nlen, ns] = readUleb(body, p);
        const name = td.decode(body.subarray(ns, ns + nlen));
        p = ns + nlen + 1;
        const [, nextP] = readUleb(body, p);
        p = nextP;
        if (name.startsWith("__wbindgen_describe_") || name.startsWith("__wbg_jspi_")) {
          continue;
        }
        kept.push(body.subarray(entryStart, p));
      }
      const newBody = Buffer.concat([writeUleb(kept.length), ...kept]);
      chunks.push(Buffer.from([id]), writeUleb(newBody.length), newBody);
      continue;
    }

    chunks.push(Buffer.from([id]), writeUleb(secLen), body);
  }
  return Buffer.concat(chunks);
}

function runCargo(args) {
  try {
    execFileSync("cargo", [...args, "--offline"], { stdio: "inherit", env: baseEnv });
  } catch {
    execFileSync("cargo", args, { stdio: "inherit", env: baseEnv });
  }
}

console.log("1) cargo test (natywne testy rust/sheet-formula)...");
runCargo(["test", "--manifest-path", path.join(CRATE_DIR, "Cargo.toml")]);

console.log("2) cargo build --release --target wasm32-unknown-unknown...");
runCargo([
  "build",
  "--release",
  "--target",
  "wasm32-unknown-unknown",
  "--manifest-path",
  path.join(CRATE_DIR, "Cargo.toml"),
]);

const rawWasm = path.join(CRATE_DIR, "target", "wasm32-unknown-unknown", "release", "sheet_formula.wasm");
fs.mkdirSync(OUT_DIR, { recursive: true });

const stripped = stripWasmBindgenMetadata(fs.readFileSync(rawWasm));
const tmpStripped = path.join(OUT_DIR, ".sheet-formula.stripped.tmp.wasm");
fs.writeFileSync(tmpStripped, stripped);

let optimized = false;
try {
  console.log("3) wasm-opt -Oz...");
  execFileSync(
    "wasm-opt",
    [
      "-Oz",
      "--enable-bulk-memory",
      "--enable-nontrapping-float-to-int",
      "--enable-sign-ext",
      "--enable-reference-types",
      "--enable-multivalue",
      "--strip-debug",
      "--strip-producers",
      tmpStripped,
      "-o",
      OUT_WASM,
    ],
    { stdio: "inherit", env: baseEnv },
  );
  optimized = true;
} catch {
  console.warn("wasm-opt niedostępny — zapisuję wersję po strip metadanych.");
  fs.copyFileSync(tmpStripped, OUT_WASM);
} finally {
  if (fs.existsSync(tmpStripped)) fs.unlinkSync(tmpStripped);
}

const bytes = fs.readFileSync(OUT_WASM);
const gz = zlib.gzipSync(bytes, { level: 9 });
const br = zlib.brotliCompressSync(bytes, {
  params: { [zlib.constants.BROTLI_PARAM_QUALITY]: 11 },
});
console.log(
  `\nGotowe: ${path.relative(ROOT, OUT_WASM)} (${(bytes.length / 1024).toFixed(1)} KB surowy, ${(gz.length / 1024).toFixed(1)} KB gzip, ${(br.length / 1024).toFixed(1)} KB brotli${optimized ? ", po wasm-opt -Oz" : ""})`,
);

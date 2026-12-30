// @ts-check
// Buduje produkcyjny moduł rust/sheet-formula -> app/wasm/sheet-formula.wasm.
// Usuwa zbędne metadane wasm-bindgen (__wasm_bindgen_unstable, __wbindgen_describe_*)
// i uruchamia wasm-opt -Oz (jeśli dostępny) -> ~1 262 KB surowy / ~335 KB brotli.
// IronCalc ma naszą małą poprawkę (polski przecinek w tekście): rust/sheet-formula/ironcalc-pl.patch nakładany na
// oryginalne źródła 0.9.1. Skrypt rozpakowuje je za każdym razem od nowa, więc zmiany wprowadzaj w pliku .patch.
// Uruchom: npm run build:wasm:formula
import { execFileSync } from "node:child_process";
import crypto from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import zlib from "node:zlib";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const CRATE_DIR = path.join(ROOT, "rust", "sheet-formula");
const OUT_DIR = path.join(ROOT, "app", "wasm");
const OUT_WASM = path.join(OUT_DIR, "sheet-formula.wasm");

const IRONCALC = "ironcalc_base-0.9.1";
const IRONCALC_SHA256 = "ecf55ea346dcda5e0f0034d8300dc2d40ffbcb64e7c4db23bfa1d8a0cf11c738"; // z rejestru crates.io

const CARGO_HOME = process.env.CARGO_HOME || path.join(process.env.HOME || "", ".cargo");
const cargoBin = path.join(CARGO_HOME, "bin");
const baseEnv = {
  ...process.env,
  PATH: `${cargoBin}:/opt/homebrew/bin:${process.env.PATH || ""}`,
  CARGO_HTTP_MULTIPLEXING: "false",
  // Komunikaty paniki niosą ścieżki źródeł: bez tego w pliku .wasm zostaje katalog domowy budującego
  RUSTFLAGS: [process.env.RUSTFLAGS, `--remap-path-prefix=${CARGO_HOME}=/cargo`, `--remap-path-prefix=${ROOT}=/src`].filter(Boolean).join(" "),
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

/** Oryginalne źródła IronCalc (z pamięci cargo albo z crates.io) z nałożoną poprawką. */
async function preparePatchedIronCalc() {
  const targetDir = path.join(CRATE_DIR, "target");
  const cache = path.join(CARGO_HOME, "registry", "cache");
  const cached = (fs.existsSync(cache) ? fs.readdirSync(cache) : [])
    .map((registry) => path.join(cache, registry, `${IRONCALC}.crate`))
    .find((file) => fs.existsSync(file));
  const download = async () => {
    const resp = await fetch(`https://static.crates.io/crates/ironcalc_base/${IRONCALC}.crate`);
    if (!resp.ok) throw new Error(`${IRONCALC}: crates.io odpowiada ${resp.status}`);
    return Buffer.from(await resp.arrayBuffer());
  };
  const crate = cached ? fs.readFileSync(cached) : await download();
  if (crypto.createHash("sha256").update(crate).digest("hex") !== IRONCALC_SHA256) {
    throw new Error(`${IRONCALC}: suma kontrolna źródeł się nie zgadza`);
  }
  fs.mkdirSync(targetDir, { recursive: true });
  fs.rmSync(path.join(targetDir, IRONCALC), { recursive: true, force: true });
  execFileSync("tar", ["-xzf", "-", "-C", targetDir], { input: crate, stdio: ["pipe", "inherit", "inherit"] });
  execFileSync("patch", ["-p1", "-s", "-i", path.join(CRATE_DIR, "ironcalc-pl.patch")], {
    cwd: path.join(targetDir, IRONCALC),
    stdio: "inherit",
  });
}

console.log("0) źródła IronCalc + ironcalc-pl.patch...");
await preparePatchedIronCalc();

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

// office-crypt-test.mjs — klocek haseł: kopie w app/ są co do bajtu takie jak w rust/office-crypt, a on sam działa (test.mjs).
import fs from "node:fs";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const at = (path) => new URL(`../${path}`, import.meta.url);
let bad = 0;
for (const [copy, source] of [["app/office-crypt.js", "rust/office-crypt/office-crypt.mjs"], ["app/wasm/office-crypt.wasm", "rust/office-crypt/office-crypt.wasm"]]) {
  if (fs.readFileSync(at(copy)).equals(fs.readFileSync(at(source)))) continue;
  bad++;
  console.error(`✗ ${copy} różni się od ${source}: skopiuj plik od nowa`);
}
if (!fs.readFileSync(at("assets/licenses/office-crypt.txt"), "utf8").includes("craft-offcrypto")) { bad++; console.error("✗ brak licencji bibliotek klocka"); }
const run = spawnSync("node", ["--test", fileURLToPath(at("rust/office-crypt/test.mjs"))], { encoding: "utf8" });
if (run.status !== 0) { bad++; console.error(`✗ rust/office-crypt/test.mjs\n${run.stdout}${run.stderr}`); }
if (!bad) console.log("✅ klocek haseł: kopie zgodne, testy przechodzą");
process.exit(bad ? 1 : 0);

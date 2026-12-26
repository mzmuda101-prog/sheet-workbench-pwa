// node --test rust/office-crypt/test.mjs — bez Rusta, sieci i przeglądarki. Skąd są pliki: README.md.
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import fs from "node:fs";
import test from "node:test";
import { loadOfficeCrypt } from "./office-crypt.mjs";

const read = (/** @type {string} */ name) => new Uint8Array(fs.readFileSync(new URL(name, import.meta.url)));
const crypt = await loadOfficeCrypt(read("office-crypt.wasm"));
const sha256 = (/** @type {Uint8Array} */ bytes) => createHash("sha256").update(bytes).digest("hex");
const code = (/** @type {string} */ expected) => (/** @type {any} */ e) => e.name === "OfficeCryptError" && e.code === expected;
const agile = read("fixtures/example_password.docx");
const zip = await crypt.decrypt(agile, "Password1234_");

// Skróty policzone z wyniku msoffcrypto-tool 6.1.2, nie z naszego.
for (const [file, password, hash] of [
  ["example_password.docx", "Password1234_", "8c8212db6e624bfc69286e94d09b7e68c753ee86b6826e51427a33c841f133d1"],
  ["example_password.xlsx", "Password1234_", "4dd9dd0ccbfc7fb8769f1f3307830d3cc4c5042e32d619f4b2835fada89d13c6"],
  ["ecma376agile_sha1_password.xlsx", "Password1234_", "4dd9dd0ccbfc7fb8769f1f3307830d3cc4c5042e32d619f4b2835fada89d13c6"],
  ["protected_agile.docx", "VelvetSweatshop", "df43c98abaeb4104c4bcc92174e59a7dd1d14e8df5cb8820a31a963fbb8e0427"],
  ["protect.xlsx", "VelvetSweatshop", "d0cb0996f2dad255e9fe914675419286f049cbd933dd70f51074ed4f32aba42e"],
]) {
  test(`otwiera ${file}`, async () => assert.equal(sha256(await crypt.decrypt(read(`fixtures/${file}`), password)), hash));
}

test("zapis i otwarcie oddają te same bajty, każdy zapis jest inny", async () => {
  for (const password of ["Zażółć gęślą jaźń", " ze spacją ", "klucz 🔑", "a".repeat(255)]) {
    const file = await crypt.encrypt(zip, password);
    assert.deepEqual(await crypt.decrypt(file, password), zip);
    assert.notDeepEqual(await crypt.encrypt(zip, password), file); // świeże sole i klucz
  }
  for (const size of [0, 1, 15, 16, 4095, 4096, 4097, 70000]) {
    const bytes = new Uint8Array(size).map((_, i) => i * 7);
    assert.deepEqual(await crypt.decrypt(await crypt.encrypt(bytes, "x"), "x"), bytes, `${size} B`);
  }
});

test("losowość idzie z crypto.getRandomValues", async (t) => {
  const real = crypto.getRandomValues.bind(crypto);
  let drawn = 0; // liczone w chwili wywołania: gdy pamięć WASM urośnie, stary widok ma długość 0
  t.mock.method(crypto, "getRandomValues", (/** @type {Uint8Array} */ view) => { drawn += view.length; return real(view); });
  await crypt.encrypt(zip, "x");
  assert.equal(drawn, 16 + 16 + 32 + 16 + 64); // dwie sole, klucz, weryfikator, sól HMAC
});

test("błędy hasła są rozróżnialne", async () => {
  await assert.rejects(crypt.decrypt(agile, "password1234_"), code("wrong-password"));
  await assert.rejects(crypt.decrypt(agile), code("password-required"));
  await assert.rejects(crypt.encrypt(zip, ""), code("bad-password"));
  await assert.rejects(crypt.encrypt(zip, "a".repeat(256)), code("bad-password"));
});

test("plik bez hasła, stary .doc i śmieci to not-encrypted", async () => {
  const oldDoc = new Uint8Array(await crypt.encrypt(zip, "x")); // pojemnik OLE bez strumienia EncryptedPackage
  const name = Buffer.from("EncryptedPackage", "utf16le");
  const at = Buffer.from(oldDoc.buffer).lastIndexOf(name);
  oldDoc.set(Buffer.from("WordDocumentABCD", "utf16le"), at);
  for (const bytes of [zip, oldDoc, new Uint8Array(), new Uint8Array(5000).fill(9)]) {
    await assert.rejects(crypt.decrypt(bytes, "x"), code("not-encrypted"));
  }
});

test("ucięty albo zmieniony plik Agile nigdy nie oddaje innych bajtów", async () => {
  const outcome = async (/** @type {Uint8Array} */ bytes) => {
    try {
      assert.deepEqual(await crypt.decrypt(bytes, "Password1234_"), zip); // bajt nieistotny (wyrównanie sektora)
      return "ok";
    } catch (e) {
      if (/** @type {any} */ (e).name !== "OfficeCryptError") throw e;
      return /** @type {any} */ (e).code;
    }
  };
  assert.equal(await outcome(agile.subarray(0, agile.length / 2)), "damaged");
  const inPackage = agile.slice();
  inPackage[9000] ^= 1;
  assert.equal(await outcome(inPackage), "damaged"); // HMAC
  for (let i = 0; i < 60; i++) {
    const changed = agile.slice();
    changed[Math.floor((agile.length * i) / 60)] ^= 0x55;
    assert.notEqual(await outcome(changed), "failed");
    assert.notEqual(await outcome(agile.subarray(0, Math.floor((agile.length * i) / 60))), "failed");
  }
});

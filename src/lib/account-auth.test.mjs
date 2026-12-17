import assert from "node:assert/strict";
import test from "node:test";
import { hashAccountPassword, passwordVariants, verifyAccountPassword } from "./account-auth.ts";

test("the exact password signs in and a different one does not", async () => {
  const { salt, hash } = await hashAccountPassword("correct horse battery");
  assert.equal(await verifyAccountPassword("correct horse battery", salt, hash), true);
  assert.equal(await verifyAccountPassword("correct horse batterx", salt, hash), false);
  assert.equal(await verifyAccountPassword("Correct horse battery", salt, hash), false);
});

test("a stray space saved at sign-up or typed at sign-in still matches", async () => {
  const saved = await hashAccountPassword("my long password ");
  assert.equal(await verifyAccountPassword("my long password", saved.salt, saved.hash), true);
  const typed = await hashAccountPassword("my long password");
  assert.equal(await verifyAccountPassword("  my long password ", typed.salt, typed.hash), true);
});

test("accented letters match in either Unicode form", async () => {
  const nfd = "café-password-1".normalize("NFD");
  const { salt, hash } = await hashAccountPassword(nfd);
  assert.equal(await verifyAccountPassword("café-password-1".normalize("NFC"), salt, hash), true);
  assert.ok(passwordVariants("abc").includes("abc"));
});

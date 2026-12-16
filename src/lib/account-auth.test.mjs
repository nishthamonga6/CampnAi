import assert from "node:assert/strict";
import test from "node:test";
import {
  createVerificationToken,
  hashAccountPassword,
  hashVerificationToken,
  isCampnaiEmail,
  normalizeAccountEmail,
  verifyAccountPassword,
} from "./account-auth.ts";

test("account email is normalized and restricted to the CampnAi domain", () => {
  assert.equal(normalizeAccountEmail("  User@CampnAi.com "), "user@campnai.com");
  assert.equal(isCampnaiEmail("User@CampnAi.com"), true);
  assert.equal(isCampnaiEmail("user@example.com"), false);
  assert.equal(isCampnaiEmail("user@notcampnai.com"), false);
  assert.equal(isCampnaiEmail("user@other@campnai.com"), false);
});

test("account passwords are salted and verified without storing plaintext", async () => {
  const first = await hashAccountPassword("correct horse battery staple");
  const second = await hashAccountPassword("correct horse battery staple");

  assert.notEqual(first.salt, second.salt);
  assert.notEqual(first.hash, second.hash);
  assert.equal(await verifyAccountPassword("correct horse battery staple", first.salt, first.hash), true);
  assert.equal(await verifyAccountPassword("wrong password", first.salt, first.hash), false);
});

test("verification tokens are random and only their hashes are stored", () => {
  const first = createVerificationToken();
  const second = createVerificationToken();
  assert.notEqual(first.token, second.token);
  assert.equal(first.hash, hashVerificationToken(first.token));
  assert.notEqual(first.hash, first.token);
});

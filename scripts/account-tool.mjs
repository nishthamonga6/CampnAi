#!/usr/bin/env node
// Check or set a personal CampnAi account's password directly in MongoDB,
// without the reset email.
//
//   npm run account -- check someone@campnai.com
//   npm run account -- set-password someone@campnai.com
//   npm run account -- delete-all-members
//
// Reads MONGODB_URI (and MONGODB_DB, default "campnai") from the environment
// or from .env.local. Use the same values as the live site in Vercel.
// Passwords are typed hidden and never printed.

import { randomBytes, scrypt, timingSafeEqual } from "node:crypto";
import { existsSync, readFileSync } from "node:fs";
import { MongoClient } from "mongodb";

const MIN_PASSWORD_LENGTH = 12;

function loadEnvFile(path) {
  if (!existsSync(path)) return;
  for (const line of readFileSync(path, "utf8").split(/\r?\n/)) {
    const match = line.match(/^\s*(?:export\s+)?([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*)\s*$/);
    if (!match || process.env[match[1]] !== undefined) continue;
    let value = match[2];
    if (/^(["']).*\1$/.test(value)) value = value.slice(1, -1);
    process.env[match[1]] = value;
  }
}

function derive(password, salt) {
  return new Promise((resolve, reject) => {
    scrypt(password, salt, 64, { N: 16_384, r: 8, p: 1, maxmem: 64 * 1024 * 1024 }, (error, key) =>
      error ? reject(error) : resolve(key),
    );
  });
}

// Must match passwordVariants in src/lib/account-auth.ts.
function passwordVariants(password) {
  const variants = new Set();
  for (const form of [password, password.normalize("NFC"), password.normalize("NFD"), password.normalize("NFKC")]) {
    variants.add(form);
    variants.add(form.trim());
    variants.add(`${form.trim()} `); // a space pasted in at sign-up
  }
  return [...variants].filter((variant) => variant.length > 0);
}

function askHidden(question) {
  return new Promise((resolve, reject) => {
    const input = process.stdin;
    if (!input.isTTY) return reject(new Error("Run this in a terminal so the password can be typed hidden."));
    input.setRawMode(true); // hide typing before showing the prompt
    process.stdout.write(question);
    input.resume();
    input.setEncoding("utf8");
    let value = "";
    const onData = (chunk) => {
      for (const char of chunk) {
        if (char === "\r" || char === "\n") {
          input.setRawMode(false);
          input.pause();
          input.off("data", onData);
          process.stdout.write("\n");
          return resolve(value);
        }
        if (char === "\u0003") {
          process.stdout.write("\n");
          process.exit(130);
        }
        if (char === "\u007f" || char === "\b") value = value.slice(0, -1);
        else value += char;
      }
    };
    input.on("data", onData);
  });
}

function askLine(question) {
  return new Promise((resolve) => {
    process.stdout.write(question);
    process.stdin.resume();
    process.stdin.setEncoding("utf8");
    process.stdin.once("data", (chunk) => {
      process.stdin.pause();
      resolve(String(chunk).trim());
    });
  });
}

/** Deletes every personal account so everyone signs up again. The team login is not stored here and is kept. */
async function deleteAllMembers(accounts, dbName) {
  const team = (process.env.CAMPNAI_TEAM_EMAIL ?? "").trim().toLowerCase();
  const filter = team ? { _id: { $ne: team } } : {};
  const count = await accounts.countDocuments(filter);
  if (!count) {
    console.log(`There are no personal accounts in ${dbName}. Nothing to delete.`);
    return;
  }
  console.log(`This permanently deletes ${count} personal account${count === 1 ? "" : "s"} in ${dbName}.`);
  console.log("Everyone will need to sign up again. The team login and all sheets are kept.");
  if ((await askLine('Type DELETE to continue: ')) !== "DELETE") {
    console.log("Nothing was deleted.");
    return;
  }
  const result = await accounts.deleteMany(filter);
  console.log(`Deleted ${result.deletedCount} account${result.deletedCount === 1 ? "" : "s"}.`);
}

async function main() {
  const [command, rawEmail] = process.argv.slice(2);
  const email = (rawEmail ?? "").trim().toLowerCase();
  const needsEmail = command === "check" || command === "set-password";
  if (!(needsEmail || command === "delete-all-members") || (needsEmail && !/^[^\s@]+@campnai\.com$/.test(email))) {
    console.log(
      "Usage:\n  npm run account -- check you@campnai.com\n  npm run account -- set-password you@campnai.com\n  npm run account -- delete-all-members",
    );
    process.exit(1);
  }

  loadEnvFile(".env.local");
  const uri = process.env.MONGODB_URI?.trim();
  if (!uri) {
    console.log("MONGODB_URI is not set. Copy it from Vercel (Settings → Environment Variables) into .env.local, then run this again.");
    process.exit(1);
  }
  const dbName = process.env.MONGODB_DB?.trim() || "campnai";

  const client = new MongoClient(uri, { serverSelectionTimeoutMS: 10_000 });
  try {
    await client.connect();
    const accounts = client.db(dbName).collection("accounts");
    if (command === "delete-all-members") return await deleteAllMembers(accounts, dbName);
    const account = await accounts.findOne({ _id: email });
    console.log(`Database: ${dbName}`);

    if (command === "check") {
      if (!account) {
        const total = await accounts.countDocuments();
        console.log(`No account for ${email} in this database (it has ${total} account${total === 1 ? "" : "s"}).`);
        console.log("Sign up again on the live site, or check that MONGODB_URI/MONGODB_DB match Vercel.");
        return;
      }
      console.log(`Account found for ${email}, created ${account.createdAt ? new Date(account.createdAt).toISOString() : "at an unknown time"}.`);
      if (account.resetCodeHash) console.log("A reset code is outstanding (it does not change the password).");
      const password = await askHidden("Password to test (hidden): ");
      const expected = Buffer.from(String(account.passwordHash ?? ""), "hex");
      let match = false;
      for (const variant of passwordVariants(password)) {
        const actual = await derive(variant, String(account.passwordSalt ?? ""));
        if (actual.length === expected.length && timingSafeEqual(actual, expected)) match = true;
      }
      console.log(
        match
          ? "That password matches. Sign-in should work: make sure you are on the live site and typing it by hand."
          : `That password does not match this account. Set a new one with: npm run account -- set-password ${email}`,
      );
      return;
    }

    if (!account) {
      console.log(`No account for ${email} in this database. Sign up on the live site instead.`);
      process.exit(1);
    }
    const password = await askHidden(`New password for ${email} (hidden, at least ${MIN_PASSWORD_LENGTH} characters): `);
    if (password.length < MIN_PASSWORD_LENGTH) {
      console.log(`Use at least ${MIN_PASSWORD_LENGTH} characters.`);
      process.exit(1);
    }
    if ((await askHidden("Type it again: ")) !== password) {
      console.log("The two passwords don't match. Nothing was changed.");
      process.exit(1);
    }
    const salt = randomBytes(16).toString("hex");
    const hash = (await derive(password, salt)).toString("hex");
    await accounts.updateOne(
      { _id: email },
      {
        $set: { passwordSalt: salt, passwordHash: hash },
        $unset: { resetCodeHash: "", resetExpiresAt: "", resetSentAt: "", resetAttempts: "" },
      },
    );
    console.log(`Password updated for ${email}. Sign in on the live site with the new password.`);
  } finally {
    await client.close();
  }
}

main().catch((error) => {
  const message = String(error?.message ?? error).replace(/mongodb(\+srv)?:\/\/[^@\s]*@/gi, "mongodb$1://<credentials>@");
  console.log(`Error: ${message}`);
  process.exit(1);
});

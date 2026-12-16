import { createHash, randomBytes, scrypt, timingSafeEqual } from "node:crypto";

const PASSWORD_KEY_LENGTH = 64;

export type AccountDocument = {
  _id: string;
  email: string;
  passwordSalt: string;
  passwordHash: string;
  createdAt: Date;
  verifiedAt?: Date;
  verificationTokenHash?: string;
  verificationExpiresAt?: Date;
};

function derivePassword(password: string, salt: string): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    scrypt(password, salt, PASSWORD_KEY_LENGTH, { N: 16_384, r: 8, p: 1, maxmem: 64 * 1024 * 1024 }, (error, key) => {
      if (error) reject(error);
      else resolve(key);
    });
  });
}

export function normalizeAccountEmail(email: string) {
  return email.trim().toLowerCase();
}

export function isCampnaiEmail(email: string) {
  return /^[^\s@]+@campnai\.com$/.test(normalizeAccountEmail(email));
}

export async function hashAccountPassword(password: string) {
  const salt = randomBytes(16).toString("hex");
  const hash = await derivePassword(password, salt);
  return { salt, hash: hash.toString("hex") };
}

export async function verifyAccountPassword(password: string, salt: string, expectedHash: string) {
  if (!/^[a-f0-9]{32}$/.test(salt) || !/^[a-f0-9]{128}$/.test(expectedHash)) return false;
  const actual = await derivePassword(password, salt);
  const expected = Buffer.from(expectedHash, "hex");
  return actual.length === expected.length && timingSafeEqual(actual, expected);
}

export function createVerificationToken() {
  const token = randomBytes(32).toString("base64url");
  return { token, hash: hashVerificationToken(token) };
}

export function hashVerificationToken(token: string) {
  return createHash("sha256").update(token).digest("hex");
}

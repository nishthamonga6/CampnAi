import { randomBytes, scrypt, timingSafeEqual } from "node:crypto";

const PASSWORD_KEY_LENGTH = 64;
export const MIN_ACCOUNT_PASSWORD_LENGTH = 12;

export type AccountDocument = {
  _id: string;
  email: string;
  passwordSalt: string;
  passwordHash: string;
  createdAt: Date;
  /** Set while a password-reset code is outstanding. */
  resetCodeHash?: string;
  resetExpiresAt?: Date;
  resetSentAt?: Date;
  resetAttempts?: number;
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

/** The shared team login configured in CAMPNAI_TEAM_EMAIL, or "" when unset. */
export function teamAccountEmail() {
  return normalizeAccountEmail(process.env.CAMPNAI_TEAM_EMAIL ?? "");
}

export function isTeamAccount(email: string) {
  const team = teamAccountEmail();
  return team !== "" && normalizeAccountEmail(email) === team;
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

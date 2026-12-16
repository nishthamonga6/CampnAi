import { createHmac, timingSafeEqual } from "node:crypto";
import { cookies } from "next/headers";
import { isCampnaiEmail, normalizeAccountEmail } from "@/lib/account-auth";

const SESSION_COOKIE = "campnai_team_session";
const SESSION_DURATION_SECONDS = 60 * 60 * 12;

type SessionPayload = {
  email: string;
  expiresAt: number;
  verifiedAccount: true;
};

function getSessionSecret() {
  const secret = process.env.CAMPNAI_SESSION_SECRET;
  if (!secret) {
    throw new Error("CAMPNAI_SESSION_SECRET is not configured.");
  }
  return secret;
}

function signPayload(payload: string) {
  return createHmac("sha256", getSessionSecret())
    .update(payload)
    .digest("base64url");
}

function equalsSafely(left: string, right: string) {
  const leftBuffer = Buffer.from(left);
  const rightBuffer = Buffer.from(right);
  return (
    leftBuffer.length === rightBuffer.length &&
    timingSafeEqual(leftBuffer, rightBuffer)
  );
}

export async function createTeamSession(email: string) {
  const normalizedEmail = normalizeAccountEmail(email);
  if (!isCampnaiEmail(normalizedEmail)) throw new Error("CampnAi accounts must use an @campnai.com email address.");
  const expiresAt = Date.now() + SESSION_DURATION_SECONDS * 1000;
  const payload = Buffer.from(
    JSON.stringify({ email: normalizedEmail, expiresAt, verifiedAccount: true } satisfies SessionPayload),
  ).toString("base64url");
  const token = `${payload}.${signPayload(payload)}`;

  const cookieStore = await cookies();
  cookieStore.set(SESSION_COOKIE, token, {
    httpOnly: true,
    secure: process.env.NODE_ENV === "production",
    sameSite: "lax",
    path: "/",
    maxAge: SESSION_DURATION_SECONDS,
  });
}

export async function getTeamSession(): Promise<SessionPayload | null> {
  const token = (await cookies()).get(SESSION_COOKIE)?.value;
  if (!token) {
    return null;
  }

  const [payload, signature, extra] = token.split(".");
  if (!payload || !signature || extra || !equalsSafely(signPayload(payload), signature)) {
    return null;
  }

  try {
    const parsed: unknown = JSON.parse(
      Buffer.from(payload, "base64url").toString("utf8"),
    );
    if (
      typeof parsed !== "object" ||
      parsed === null ||
      !("email" in parsed) ||
      typeof parsed.email !== "string" ||
      !("expiresAt" in parsed) ||
      typeof parsed.expiresAt !== "number" ||
      !("verifiedAccount" in parsed) ||
      parsed.verifiedAccount !== true ||
      parsed.expiresAt <= Date.now() ||
      !isCampnaiEmail(parsed.email)
    ) {
      return null;
    }

    return { email: normalizeAccountEmail(parsed.email), expiresAt: parsed.expiresAt, verifiedAccount: true };
  } catch {
    return null;
  }
}

export async function clearTeamSession() {
  const cookieStore = await cookies();
  cookieStore.delete(SESSION_COOKIE);
}

export function safeCredentialMatch(value: string, expected: string) {
  return equalsSafely(value, expected);
}

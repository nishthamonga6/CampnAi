import { NextResponse } from "next/server";
import {
  hashAccountPassword,
  isCampnaiEmail,
  isTeamAccount,
  MIN_ACCOUNT_PASSWORD_LENGTH,
  normalizeAccountEmail,
  verifyAccountPassword,
  type AccountDocument,
} from "@/lib/account-auth";
import { createTeamSession } from "@/lib/auth";
import { describeMongoError, getMongoDb, logMongoError, MongoConfigurationError } from "@/lib/mongodb";

export const runtime = "nodejs";

function fail(message: string, status: number) {
  return NextResponse.json({ error: message }, { status });
}

export async function POST(request: Request) {
  let body: unknown;
  try {
    body = await request.json();
  } catch {
    return fail("Enter a valid email address and password.", 400);
  }
  const { email, password } = (body ?? {}) as { email?: unknown; password?: unknown };
  if (typeof email !== "string" || typeof password !== "string" || email.length > 254 || password.length > 256) {
    return fail("Enter a valid email address and password.", 400);
  }
  const normalizedEmail = normalizeAccountEmail(email);
  if (!isCampnaiEmail(normalizedEmail)) {
    return fail("Sign-up is limited to @campnai.com email addresses.", 400);
  }
  if (isTeamAccount(normalizedEmail)) {
    return fail("This is the shared team login. Use Sign in instead.", 400);
  }
  if (password.length < MIN_ACCOUNT_PASSWORD_LENGTH) {
    return fail(`Use a password with at least ${MIN_ACCOUNT_PASSWORD_LENGTH} characters.`, 400);
  }
  if (!process.env.CAMPNAI_SESSION_SECRET) {
    return fail("Sign-up is not configured on this server. Missing environment variable: CAMPNAI_SESSION_SECRET.", 500);
  }

  try {
    const accounts = (await getMongoDb()).collection<AccountDocument>("accounts");
    const { salt, hash } = await hashAccountPassword(password);
    try {
      await accounts.insertOne({
        _id: normalizedEmail,
        email: normalizedEmail,
        passwordSalt: salt,
        passwordHash: hash,
        createdAt: new Date(),
      });
    } catch (error) {
      if ((error as { code?: unknown })?.code === 11000) {
        // Signing up again with the same email and password just signs in.
        const existing = await accounts.findOne({ _id: normalizedEmail });
        if (existing && await verifyAccountPassword(password, existing.passwordSalt, existing.passwordHash)) {
          await createTeamSession(normalizedEmail);
          return NextResponse.json({ ok: true });
        }
        return fail(
          "An account with this email already exists, with a different password. Use Sign in, or Forgot password? to set a new one.",
          409,
        );
      }
      throw error;
    }
    await createTeamSession(normalizedEmail);
    return NextResponse.json({ ok: true });
  } catch (error) {
    if (!(error instanceof MongoConfigurationError)) logMongoError("api/auth/signup", error);
    return fail(describeMongoError(error) ?? "Could not create the account. Try again shortly.", 503);
  }
}

import { NextResponse } from "next/server";
import {
  hashAccountPassword,
  isCampnaiEmail,
  MIN_ACCOUNT_PASSWORD_LENGTH,
  normalizeAccountEmail,
  type AccountDocument,
} from "@/lib/account-auth";
import { createTeamSession } from "@/lib/auth";
import { describeMongoError, getMongoDb, logMongoError, MongoConfigurationError } from "@/lib/mongodb";
import { MAX_RESET_ATTEMPTS, resetCodeMatches } from "@/lib/password-reset";

export const runtime = "nodejs";

const INVALID = "That code is not correct or has expired. Request a new code and try again.";

function fail(message: string, status: number) {
  return NextResponse.json({ error: message }, { status });
}

export async function POST(request: Request) {
  const body = (await request.json().catch(() => null)) as { email?: unknown; code?: unknown; password?: unknown } | null;
  const email = typeof body?.email === "string" && body.email.length <= 254 ? normalizeAccountEmail(body.email) : "";
  const code = typeof body?.code === "string" ? body.code.replace(/\s/g, "") : "";
  const password = typeof body?.password === "string" ? body.password : "";
  if (!isCampnaiEmail(email)) return fail("Enter your @campnai.com email address.", 400);
  if (!/^\d{6}$/.test(code)) return fail("Enter the 6-digit code from the email.", 400);
  if (password.length < MIN_ACCOUNT_PASSWORD_LENGTH || password.length > 256) {
    return fail(`Use a new password with at least ${MIN_ACCOUNT_PASSWORD_LENGTH} characters.`, 400);
  }
  if (!process.env.CAMPNAI_SESSION_SECRET) return fail("Password reset is not configured on this server.", 500);

  try {
    const accounts = (await getMongoDb()).collection<AccountDocument>("accounts");
    const account = await accounts.findOne({ _id: email });
    if (
      !account?.resetCodeHash ||
      !account.resetExpiresAt ||
      account.resetExpiresAt.getTime() <= Date.now() ||
      (account.resetAttempts ?? 0) >= MAX_RESET_ATTEMPTS
    ) {
      return fail(INVALID, 400);
    }
    if (!resetCodeMatches(email, code, account.resetCodeHash)) {
      // Count the wrong guess; after a few the code stops working.
      await accounts.updateOne({ _id: email, resetCodeHash: account.resetCodeHash }, { $inc: { resetAttempts: 1 } });
      const left = MAX_RESET_ATTEMPTS - (account.resetAttempts ?? 0) - 1;
      return fail(left > 0 ? `That code is not correct. ${left} ${left === 1 ? "try" : "tries"} left.` : INVALID, 400);
    }

    const { salt, hash } = await hashAccountPassword(password);
    // Only the code that was checked may be used, and only once.
    const updated = await accounts.updateOne(
      { _id: email, resetCodeHash: account.resetCodeHash },
      {
        $set: { passwordSalt: salt, passwordHash: hash },
        $unset: { resetCodeHash: "", resetExpiresAt: "", resetAttempts: "", resetSentAt: "" },
      },
    );
    if (!updated.matchedCount) return fail(INVALID, 400);
    await createTeamSession(email);
    return NextResponse.json({ ok: true });
  } catch (error) {
    if (!(error instanceof MongoConfigurationError)) logMongoError("api/auth/reset", error);
    return fail(describeMongoError(error) ?? "Could not reset the password. Try again shortly.", 503);
  }
}

import { NextResponse } from "next/server";
import { isCampnaiEmail, isTeamAccount, normalizeAccountEmail, type AccountDocument } from "@/lib/account-auth";
import { describeMongoError, getMongoDb, logMongoError, MongoConfigurationError } from "@/lib/mongodb";
import {
  createResetCode,
  EmailNotConfiguredError,
  hashResetCode,
  isResetEmailConfigured,
  RESET_CODE_LIFETIME_MS,
  RESET_RESEND_AFTER_MS,
  ResetEmailError,
  sendResetCodeEmail,
} from "@/lib/password-reset";

export const runtime = "nodejs";

// The same reply whether or not the account exists, so this cannot be used to find accounts.
const SENT = "If an account exists for that email, a 6-digit code has been sent to it. It expires in 15 minutes.";

function fail(message: string, status: number) {
  return NextResponse.json({ error: message }, { status });
}

export async function POST(request: Request) {
  const body = (await request.json().catch(() => null)) as { email?: unknown } | null;
  const email = typeof body?.email === "string" && body.email.length <= 254 ? normalizeAccountEmail(body.email) : "";
  if (!isCampnaiEmail(email)) return fail("Enter your @campnai.com email address.", 400);
  if (isTeamAccount(email)) {
    return fail("The shared team password is set by the CampnAi admin and can't be reset here.", 400);
  }
  if (!isResetEmailConfigured()) return fail(new EmailNotConfiguredError().message, 503);
  if (!process.env.CAMPNAI_SESSION_SECRET) return fail("Password reset is not configured on this server.", 500);

  try {
    const accounts = (await getMongoDb()).collection<AccountDocument>("accounts");
    const account = await accounts.findOne({ _id: email }, { projection: { resetSentAt: 1 } });
    if (!account) return NextResponse.json({ ok: true, message: SENT });
    if (account.resetSentAt && Date.now() - account.resetSentAt.getTime() < RESET_RESEND_AFTER_MS) {
      return fail("A code was sent less than a minute ago. Check your inbox, or wait a minute and try again.", 429);
    }

    const code = createResetCode();
    await accounts.updateOne(
      { _id: email },
      {
        $set: {
          resetCodeHash: hashResetCode(email, code),
          resetExpiresAt: new Date(Date.now() + RESET_CODE_LIFETIME_MS),
          resetSentAt: new Date(),
          resetAttempts: 0,
        },
      },
    );
    try {
      await sendResetCodeEmail(email, code);
    } catch (error) {
      // Nothing was sent, so forget this code: the person can try again straight away.
      await accounts
        .updateOne({ _id: email }, { $unset: { resetCodeHash: "", resetExpiresAt: "", resetSentAt: "", resetAttempts: "" } })
        .catch(() => undefined);
      throw error;
    }
    return NextResponse.json({ ok: true, message: SENT });
  } catch (error) {
    if (error instanceof EmailNotConfiguredError) return fail(error.message, 503);
    if (error instanceof ResetEmailError) return fail(error.message, 502);
    if (!(error instanceof MongoConfigurationError)) logMongoError("api/auth/forgot", error);
    return fail(describeMongoError(error) ?? "Could not send the reset code. Try again shortly.", 503);
  }
}

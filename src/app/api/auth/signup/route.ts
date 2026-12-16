import { NextResponse } from "next/server";
import { createVerificationToken, hashAccountPassword, isCampnaiEmail, normalizeAccountEmail, type AccountDocument } from "@/lib/account-auth";
import { describeMongoError, getMongoDb, logMongoError, MongoConfigurationError } from "@/lib/mongodb";

export const runtime = "nodejs";

const VERIFICATION_LIFETIME_MS = 30 * 60 * 1000;

function fail(message: string, status: number) {
  return NextResponse.json({ error: message }, { status });
}

async function sendVerificationEmail(email: string, token: string) {
  const apiKey = process.env.RESEND_API_KEY?.trim();
  const from = process.env.CAMPNAI_EMAIL_FROM?.trim();
  const appUrl = process.env.CAMPNAI_APP_URL?.trim();
  if (!apiKey || !from || !appUrl) {
    throw new Error("Email verification is not configured. Set RESEND_API_KEY, CAMPNAI_EMAIL_FROM, and CAMPNAI_APP_URL on the server.");
  }
  let base: URL;
  try {
    base = new URL(appUrl);
  } catch {
    throw new Error("CAMPNAI_APP_URL must be a valid absolute URL.");
  }
  if (base.protocol !== "https:" && process.env.NODE_ENV === "production") {
    throw new Error("CAMPNAI_APP_URL must use HTTPS in production.");
  }
  const verifyUrl = new URL("/api/auth/verify", base);
  verifyUrl.searchParams.set("email", email);
  verifyUrl.searchParams.set("token", token);
  const response = await fetch("https://api.resend.com/emails", {
    method: "POST",
    headers: { Authorization: `Bearer ${apiKey}`, "Content-Type": "application/json" },
    body: JSON.stringify({
      from,
      to: [email],
      subject: "Verify your CampnAi account",
      text: `Verify your CampnAi account by opening this link within 30 minutes:\n${verifyUrl}`,
      html: `<p>Verify your CampnAi account within 30 minutes:</p><p><a href="${verifyUrl.toString()}">Verify email address</a></p>`,
    }),
    signal: AbortSignal.timeout(10_000),
    cache: "no-store",
  });
  if (!response.ok) {
    console.error("[auth/signup] verification email provider rejected request", { status: response.status });
    throw new Error("The verification email could not be sent. Check the email provider configuration and try again.");
  }
}

export async function POST(request: Request) {
  let body: unknown;
  try {
    body = await request.json();
  } catch {
    return fail("Enter a valid email address and password.", 400);
  }
  if (!body || typeof body !== "object" || !("email" in body) || !("password" in body)) {
    return fail("Enter a valid email address and password.", 400);
  }
  const { email, password } = body as { email?: unknown; password?: unknown };
  if (typeof email !== "string" || typeof password !== "string" || email.length > 254 || password.length > 256) {
    return fail("Enter a valid email address and password.", 400);
  }
  const normalizedEmail = normalizeAccountEmail(email);
  if (!isCampnaiEmail(normalizedEmail)) {
    return fail("Sign-up is limited to valid @campnai.com email addresses.", 400);
  }
  if (password.length < 12) {
    return fail("Use a password with at least 12 characters.", 400);
  }
  if (!process.env.RESEND_API_KEY?.trim() || !process.env.CAMPNAI_EMAIL_FROM?.trim() || !process.env.CAMPNAI_APP_URL?.trim()) {
    return fail("Account verification is not configured yet. Contact the CampnAi administrator.", 503);
  }

  const { token, hash: verificationTokenHash } = createVerificationToken();
  const verificationExpiresAt = new Date(Date.now() + VERIFICATION_LIFETIME_MS);
  try {
    const accounts = (await getMongoDb()).collection<AccountDocument>("accounts");
    const existing = await accounts.findOne({ _id: normalizedEmail });
    if (existing?.verifiedAt) {
      return NextResponse.json({ ok: true, message: "If this address can be registered, a verification email has been sent." });
    }

    if (existing) {
      const passwordData = await hashAccountPassword(password);
      await accounts.updateOne(
        { _id: normalizedEmail, verifiedAt: { $exists: false } },
        { $set: {
          passwordSalt: passwordData.salt,
          passwordHash: passwordData.hash,
          verificationTokenHash,
          verificationExpiresAt,
        } },
      );
    } else {
      const passwordData = await hashAccountPassword(password);
      try {
        await accounts.insertOne({
          _id: normalizedEmail,
          email: normalizedEmail,
          passwordSalt: passwordData.salt,
          passwordHash: passwordData.hash,
          verificationTokenHash,
          verificationExpiresAt,
          createdAt: new Date(),
        });
      } catch (error) {
        if ((error as { code?: unknown })?.code !== 11000) throw error;
        return NextResponse.json({ ok: true, message: "If this address can be registered, a verification email has been sent." });
      }
    }
    await sendVerificationEmail(normalizedEmail, token);
    return NextResponse.json({ ok: true, message: "Check your inbox for a verification link. It expires in 30 minutes." });
  } catch (error) {
    if (error instanceof Error && !(error instanceof MongoConfigurationError)) {
      if (error.message.includes("Email verification") || error.message.includes("CAMPNAI_APP_URL") || error.message.includes("verification email")) {
        return fail(error.message, 503);
      }
    }
    if (!(error instanceof MongoConfigurationError)) logMongoError("api/auth/signup", error);
    return fail(describeMongoError(error) ?? "Could not create the account. Check the server configuration and try again.", 503);
  }
}

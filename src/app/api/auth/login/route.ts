import { NextResponse } from "next/server";
import {
  isCampnaiEmail,
  normalizeAccountEmail,
  teamAccountEmail,
  verifyAccountPassword,
  type AccountDocument,
} from "@/lib/account-auth";
import { createTeamSession, safeCredentialMatch } from "@/lib/auth";
import { describeMongoError, getMongoDb, logMongoError, MongoConfigurationError } from "@/lib/mongodb";

export const runtime = "nodejs";

const WRONG_CREDENTIALS = "That email or password is not correct.";

export async function POST(request: Request) {
  let body: unknown;
  try {
    body = await request.json();
  } catch {
    return NextResponse.json({ error: "Invalid request body." }, { status: 400 });
  }
  const { email, password } = (body ?? {}) as { email?: unknown; password?: unknown };
  if (typeof email !== "string" || typeof password !== "string" || email.length > 254 || password.length > 256) {
    return NextResponse.json({ error: "Enter your email and password." }, { status: 400 });
  }
  if (!process.env.CAMPNAI_SESSION_SECRET) {
    return NextResponse.json(
      { error: "Sign-in is not configured on this server. Missing environment variable: CAMPNAI_SESSION_SECRET." },
      { status: 500 },
    );
  }

  const normalizedEmail = normalizeAccountEmail(email);

  // Shared team login, set by CAMPNAI_TEAM_EMAIL and CAMPNAI_TEAM_PASSWORD.
  const teamEmail = teamAccountEmail();
  const teamPassword = process.env.CAMPNAI_TEAM_PASSWORD ?? "";
  if (teamEmail && normalizedEmail === teamEmail) {
    if (!teamPassword || !safeCredentialMatch(password, teamPassword)) {
      return NextResponse.json({ error: WRONG_CREDENTIALS }, { status: 401 });
    }
    await createTeamSession(teamEmail);
    return NextResponse.json({ ok: true });
  }

  // Personal @campnai.com accounts created through sign-up.
  if (!isCampnaiEmail(normalizedEmail)) {
    return NextResponse.json({ error: "Use your @campnai.com email address." }, { status: 400 });
  }
  try {
    const account = await (await getMongoDb()).collection<AccountDocument>("accounts").findOne({ _id: normalizedEmail });
    if (!account || !await verifyAccountPassword(password, account.passwordSalt, account.passwordHash)) {
      return NextResponse.json({ error: WRONG_CREDENTIALS }, { status: 401 });
    }
    await createTeamSession(normalizedEmail);
    return NextResponse.json({ ok: true });
  } catch (error) {
    if (!(error instanceof MongoConfigurationError)) logMongoError("api/auth/login", error);
    return NextResponse.json(
      { error: describeMongoError(error) ?? "Could not reach the account database. Try again shortly." },
      { status: 503 },
    );
  }
}

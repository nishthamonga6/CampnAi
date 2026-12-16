import { NextResponse } from "next/server";
import { isCampnaiEmail, normalizeAccountEmail, verifyAccountPassword, type AccountDocument } from "@/lib/account-auth";
import { createTeamSession, safeCredentialMatch } from "@/lib/auth";
import { describeMongoError, getMongoDb, logMongoError, MongoConfigurationError } from "@/lib/mongodb";

export const runtime = "nodejs";

type LoginBody = {
  email?: unknown;
  password?: unknown;
};

export async function POST(request: Request) {
  let body: unknown;
  try {
    body = await request.json();
  } catch (error) {
    if (error instanceof SyntaxError) {
      return NextResponse.json({ error: "Invalid request body." }, { status: 400 });
    }
    throw error;
  }

  if (
    typeof body !== "object" ||
    body === null ||
    !("email" in body) ||
    !("password" in body)
  ) {
    return NextResponse.json(
      { error: "Enter your team email and password." },
      { status: 400 },
    );
  }

  const { email, password } = body as LoginBody;
  if (
    typeof email !== "string" ||
    typeof password !== "string" ||
    email.length > 254 ||
    password.length > 256
  ) {
    return NextResponse.json(
      { error: "Enter your team email and password." },
      { status: 400 },
    );
  }

  const sessionSecret = process.env.CAMPNAI_SESSION_SECRET;
  if (!sessionSecret) {
    return NextResponse.json(
      { error: "Sign-in is not configured on this server. Missing environment variable: CAMPNAI_SESSION_SECRET." },
      { status: 500 },
    );
  }

  const normalizedEmail = normalizeAccountEmail(email);
  if (!isCampnaiEmail(normalizedEmail)) {
    return NextResponse.json(
      { error: "Use your verified @campnai.com account." },
      { status: 400 },
    );
  }

  const teamEmail = process.env.CAMPNAI_TEAM_EMAIL ? normalizeAccountEmail(process.env.CAMPNAI_TEAM_EMAIL) : "";
  const teamPassword = process.env.CAMPNAI_TEAM_PASSWORD ?? "";
  if (
    teamEmail &&
    teamPassword &&
    isCampnaiEmail(teamEmail) &&
    safeCredentialMatch(normalizedEmail, teamEmail) &&
    safeCredentialMatch(password, teamPassword)
  ) {
    await createTeamSession(normalizedEmail);
    return NextResponse.json({ ok: true });
  }

  try {
    const account = await (await getMongoDb()).collection<AccountDocument>("accounts").findOne({ _id: normalizedEmail });
    if (!account) {
      return NextResponse.json({ error: "That email or password is not correct." }, { status: 401 });
    }
    if (!account.verifiedAt) {
      return NextResponse.json({ error: "Verify your email address before signing in." }, { status: 403 });
    }
    if (!await verifyAccountPassword(password, account.passwordSalt, account.passwordHash)) {
      return NextResponse.json({ error: "That email or password is not correct." }, { status: 401 });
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

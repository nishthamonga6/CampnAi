import { NextResponse } from "next/server";
import { createTeamSession, safeCredentialMatch } from "@/lib/auth";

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

  const configuredEmailValue = process.env.CAMPNAI_TEAM_EMAIL?.trim();
  const configuredEmail = configuredEmailValue?.toLowerCase();
  const configuredPassword = process.env.CAMPNAI_TEAM_PASSWORD;
  const sessionSecret = process.env.CAMPNAI_SESSION_SECRET;
  if (!configuredEmail || !configuredPassword || !sessionSecret) {
    const missingVariables = [];
    if (!configuredEmail) missingVariables.push("CAMPNAI_TEAM_EMAIL");
    if (!configuredPassword) missingVariables.push("CAMPNAI_TEAM_PASSWORD");
    if (!sessionSecret) missingVariables.push("CAMPNAI_SESSION_SECRET");

    return NextResponse.json(
      {
        error: `Team sign-in is not configured on this server. Missing environment variable(s): ${missingVariables.join(", ")}.`,
      },
      { status: 500 },
    );
  }

  const emailMatches = safeCredentialMatch(
    email.trim().toLowerCase(),
    configuredEmail,
  );
  const passwordMatches = safeCredentialMatch(password, configuredPassword);
  if (!emailMatches || !passwordMatches) {
    return NextResponse.json(
      { error: "That team email or password is not correct." },
      { status: 401 },
    );
  }

  await createTeamSession(configuredEmail);
  return NextResponse.json({ ok: true });
}

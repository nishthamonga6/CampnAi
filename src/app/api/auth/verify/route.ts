import { NextResponse } from "next/server";
import { createTeamSession } from "@/lib/auth";
import { hashVerificationToken, isCampnaiEmail, normalizeAccountEmail, type AccountDocument } from "@/lib/account-auth";
import { describeMongoError, getMongoDb, logMongoError, MongoConfigurationError } from "@/lib/mongodb";

export const runtime = "nodejs";

export async function GET(request: Request) {
  const url = new URL(request.url);
  const email = normalizeAccountEmail(url.searchParams.get("email") ?? "");
  const token = url.searchParams.get("token") ?? "";
  const destination = new URL("/", request.url);
  if (!isCampnaiEmail(email) || !/^[A-Za-z0-9_-]{40,50}$/.test(token)) {
    destination.searchParams.set("verification", "invalid");
    return NextResponse.redirect(destination);
  }

  try {
    const accounts = (await getMongoDb()).collection<AccountDocument>("accounts");
    const account = await accounts.findOneAndUpdate(
      { _id: email, verificationTokenHash: hashVerificationToken(token), verificationExpiresAt: { $gt: new Date() } },
      { $set: { verifiedAt: new Date() }, $unset: { verificationTokenHash: "", verificationExpiresAt: "" } },
      { returnDocument: "after" },
    );
    if (!account) {
      destination.searchParams.set("verification", "expired");
      return NextResponse.redirect(destination);
    }
    await createTeamSession(email);
    const dashboard = new URL("/dashboard", request.url);
    dashboard.searchParams.set("verification", "success");
    return NextResponse.redirect(dashboard);
  } catch (error) {
    if (!(error instanceof MongoConfigurationError)) logMongoError("api/auth/verify", error);
    destination.searchParams.set("verification", "error");
    destination.searchParams.set("message", describeMongoError(error) ?? "Account verification could not be completed.");
    return NextResponse.redirect(destination);
  }
}

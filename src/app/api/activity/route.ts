import { NextResponse } from "next/server";
import { ACTIVITY_COLLECTION, type ActivityEntry } from "@/lib/activity-log";
import { getTeamSession } from "@/lib/auth";
import { describeMongoError, getMongoDb, logMongoError, MongoConfigurationError } from "@/lib/mongodb";

export const runtime = "nodejs";

/** Recent changes to the team sheets, newest first. ?sheetId= narrows to one sheet. */
export async function GET(request: Request) {
  const session = await getTeamSession();
  if (!session) return NextResponse.json({ error: "Sign in to see the change history." }, { status: 401 });
  const params = new URL(request.url).searchParams;
  const sheetId = params.get("sheetId") ?? "";
  if (sheetId && !/^[\w-]{1,80}$/.test(sheetId)) return NextResponse.json({ error: "That sheet is not valid." }, { status: 400 });
  const limit = Math.min(100, Math.max(1, Number(params.get("limit")) || 50));
  try {
    const entries = await (await getMongoDb())
      .collection<ActivityEntry>(ACTIVITY_COLLECTION)
      .find(sheetId ? { sheetId } : {}, { projection: { _id: 0 } })
      .sort({ at: -1 })
      .limit(limit)
      .toArray();
    return NextResponse.json(
      { entries: entries.map((entry) => ({ ...entry, at: entry.at.toISOString() })) },
      { headers: { "Cache-Control": "no-store" } },
    );
  } catch (error) {
    if (!(error instanceof MongoConfigurationError)) logMongoError("api/activity", error);
    return NextResponse.json({ error: describeMongoError(error) ?? "Could not load the change history." }, { status: 503 });
  }
}

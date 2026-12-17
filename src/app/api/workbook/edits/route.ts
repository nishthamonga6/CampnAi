import { NextResponse } from "next/server";
import { getTeamSession } from "@/lib/auth";
import {
  describeMongoError,
  getMongoDb,
  logMongoError,
  MongoConfigurationError,
  teamViewOnlyResponse,
  workspaceIdForRequest,
  type TeamWorkspaceDocument,
} from "@/lib/mongodb";
import { publicSheetEdits } from "@/lib/sheet-edits";

export const runtime = "nodejs";

/** Who last changed each sheet of the workbook: { edits: { [sheetId]: { by, at } } }. */
export async function GET(request: Request) {
  const session = await getTeamSession();
  if (!session) return NextResponse.json({ error: "Sign in to see sheet history." }, { status: 401 });
  try {
    const db = await getMongoDb();
    const workspaceId = await workspaceIdForRequest(db, session.email, request.url, "read");
    if (!workspaceId) return teamViewOnlyResponse();
    const document = await db
      .collection<TeamWorkspaceDocument>("workspaces")
      .findOne({ _id: workspaceId }, { projection: { sheetEdits: 1 } });
    return NextResponse.json({ edits: publicSheetEdits(document?.sheetEdits) }, { headers: { "Cache-Control": "no-store" } });
  } catch (error) {
    if (!(error instanceof MongoConfigurationError)) logMongoError("api/workbook/edits", error);
    return NextResponse.json({ error: describeMongoError(error) ?? "Could not load sheet history." }, { status: 503 });
  }
}

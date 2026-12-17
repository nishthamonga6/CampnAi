import { after, NextResponse } from "next/server";
import { getTeamSession } from "@/lib/auth";
import {
  describeMongoError,
  getMongoDb,
  logMongoError,
  MongoConfigurationError,
  teamViewOnlyResponse,
  sharedWorkspaceId,
  teamWorkspaceId,
  workspaceIdForRequest,
  type TeamWorkspaceDocument,
} from "@/lib/mongodb";
import type { WorkbookFileRecord } from "@/lib/workbook/types";
import { isTeamAccount } from "@/lib/account-auth";
import { recordActivity } from "@/lib/activity-log";

export const runtime = "nodejs";

const WORKSPACE_COLLECTION = "workspaces";
const CHUNK_COLLECTION = "csv_file_chunks";
const MAX_FILES = 200;
const MAX_FILE_SIZE = 50_000_000;

function isFileRecord(value: unknown): value is WorkbookFileRecord {
  if (!value || typeof value !== "object") return false;
  const file = value as Partial<WorkbookFileRecord>;
  return (
    typeof file.id === "string" &&
    /^[a-zA-Z0-9-]{1,80}$/.test(file.id) &&
    typeof file.name === "string" &&
    file.name.trim().length > 0 &&
    file.name.length <= 255 &&
    (file.kind === "csv" || file.kind === "xlsx" || file.kind === "xlsm") &&
    Number.isInteger(file.sizeBytes) &&
    file.sizeBytes! > 0 &&
    file.sizeBytes! <= MAX_FILE_SIZE &&
    Array.isArray(file.sheetIds) &&
    file.sheetIds.length > 0 &&
    file.sheetIds.length <= 50 &&
    file.sheetIds.every((id) => typeof id === "string" && id.length <= 80) &&
    (file.contentHash === undefined || typeof file.contentHash === "string" && /^[a-f0-9]{64}$/.test(file.contentHash)) &&
    file.workspaceScope === undefined
  );
}

function databaseErrorResponse(error: unknown, action: "load" | "save") {
  if (!(error instanceof MongoConfigurationError)) logMongoError(`api/csv-files ${action}`, error);
  return NextResponse.json(
    { error: describeMongoError(error) ?? `Could not ${action} the shared CSV file list. Check the MongoDB server configuration.` },
    { status: 503 },
  );
}

export async function GET(request: Request) {
  const session = await getTeamSession();
  if (!session) {
    return NextResponse.json({ error: "Sign in to load shared CSV files." }, { status: 401 });
  }

  try {
    const db = await getMongoDb();
    const workspaceId = await workspaceIdForRequest(db, session.email, request.url, "read");
    if (!workspaceId) return teamViewOnlyResponse();
    const collection = db.collection<TeamWorkspaceDocument>(WORKSPACE_COLLECTION);
    const workspace = await collection.findOne(
      { _id: workspaceId },
      { projection: { files: 1 } },
    );
    const files = [...(workspace?.files ?? [])].sort((a, b) => b.uploadedAt.localeCompare(a.uploadedAt));
    return NextResponse.json({ files }, { headers: { "Cache-Control": "no-store" } });
  } catch (error) {
    return databaseErrorResponse(error, "load");
  }
}

export async function POST(request: Request) {
  const session = await getTeamSession();
  if (!session) {
    return NextResponse.json({ error: "Sign in to save shared CSV files." }, { status: 401 });
  }

  let body: unknown;
  try {
    body = await request.json();
  } catch {
    return NextResponse.json({ error: "The CSV file record is not valid JSON." }, { status: 400 });
  }
  const fileValue = body && typeof body === "object" ? (body as { file?: unknown }).file : undefined;
  if (!isFileRecord(fileValue)) {
    return NextResponse.json({ error: "The CSV file record is invalid." }, { status: 400 });
  }

  // Who added a file is set here from the session, never taken from the request.
  // eslint-disable-next-line @typescript-eslint/no-unused-vars
  const { publishedBy, publishedAt, firstPublishedAt, liveAt, uploadedBy, ...fileFields } = fileValue;
  const file: WorkbookFileRecord = {
    ...fileFields,
    uploadedBy: session.email,
    name: fileValue.name.trim(),
    sheetIds: [...new Set(fileValue.sheetIds)],
    uploadedAt: new Date().toISOString(),
    contentStored: false,
  };
  try {
    const db = await getMongoDb();
    const workspaceId = await workspaceIdForRequest(db, session.email, request.url, "write");
    if (!workspaceId) return teamViewOnlyResponse();
    const collection = db.collection<TeamWorkspaceDocument>(WORKSPACE_COLLECTION);
    const workspace = await collection.findOne(
      { _id: workspaceId },
      { projection: { workbookGzip: 1, files: 1 } },
    );
    if (!workspace?.workbookGzip) {
      return NextResponse.json(
        { error: "Save the imported sheet to MongoDB before adding it to All CSV Files." },
        { status: 409 },
      );
    }

    const existing = workspace.files ?? [];
    if (existing.some((item) => item.id === file.id)) {
      return new NextResponse(null, { status: 204 });
    }
    if (existing.length >= MAX_FILES) {
      return NextResponse.json({ error: "The shared CSV file list is full." }, { status: 409 });
    }

    await collection.updateOne(
      { _id: workspaceId },
      { $addToSet: { files: file }, $set: { updatedAt: new Date() } },
    );
    if (workspaceId === sharedWorkspaceId()) {
      after(() =>
        recordActivity(db, [{
          at: new Date(), who: session.email, action: "added file", file: file.name, fileId: file.id,
          summary: `${session.email} added file "${file.name}" to the team sheets`,
        }]),
      );
    }
    return new NextResponse(null, { status: 204 });
  } catch (error) {
    return databaseErrorResponse(error, "save");
  }
}

/** Removes a file from All CSV Files and deletes its stored original contents. */
export async function DELETE(request: Request) {
  const session = await getTeamSession();
  if (!session) {
    return NextResponse.json({ error: "Sign in to delete shared CSV files." }, { status: 401 });
  }

  const fileId = new URL(request.url).searchParams.get("id") ?? "";
  if (!/^[a-zA-Z0-9-]{1,80}$/.test(fileId)) {
    return NextResponse.json({ error: "The file to delete is invalid." }, { status: 400 });
  }

  try {
    const db = await getMongoDb();
    const workspaceId = await workspaceIdForRequest(db, session.email, request.url, "write");
    if (!workspaceId) return teamViewOnlyResponse();
    const isTeamSheets = workspaceId === sharedWorkspaceId();
    const target = isTeamSheets
      ? (await db.collection<TeamWorkspaceDocument>(WORKSPACE_COLLECTION).findOne({ _id: workspaceId }, { projection: { files: 1 } }))
          ?.files?.find((item) => item.id === fileId)
      : undefined;
    // Members can remove only the team files they added themselves.
    if (!isTeamAccount(session.email) && workspaceId !== teamWorkspaceId(session.email)) {
      const owner = target?.uploadedBy ?? target?.publishedBy;
      if (target && owner?.toLowerCase() !== session.email.toLowerCase()) {
        return NextResponse.json(
          { error: "Only the person who added this file, or the team account, can delete it." },
          { status: 403 },
        );
      }
    }
    await db.collection<TeamWorkspaceDocument>(WORKSPACE_COLLECTION).updateOne(
      { _id: workspaceId },
      { $pull: { files: { id: fileId } }, $set: { updatedAt: new Date() } },
    );
    await db.collection<{ _id: string; workspaceId: string; fileId: string }>(CHUNK_COLLECTION).deleteMany({ workspaceId, fileId });
    if (isTeamSheets && target) {
      after(() =>
        recordActivity(db, [{
          at: new Date(), who: session.email, action: "deleted file", file: target.name, fileId,
          summary: `${session.email} deleted file "${target.name}" from the team sheets`,
        }]),
      );
    }
    return new NextResponse(null, { status: 204 });
  } catch (error) {
    return databaseErrorResponse(error, "save");
  }
}

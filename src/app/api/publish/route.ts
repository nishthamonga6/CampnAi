import { createHash, randomUUID } from "node:crypto";
import { gunzipSync, gzipSync } from "node:zlib";
import { Binary } from "mongodb";
import { after, NextResponse } from "next/server";
import { isTeamAccount } from "@/lib/account-auth";
import { getTeamSession } from "@/lib/auth";
import {
  describeMongoError,
  getMongoDb,
  logMongoError,
  MongoConfigurationError,
  teamWorkspaceId,
  teamWorkspaceIdSeeded,
  type TeamWorkspaceDocument,
} from "@/lib/mongodb";
import { createWorkbook } from "@/lib/workbook/model";
import type { Sheet, Workbook, WorkbookFileRecord } from "@/lib/workbook/types";
import { parseWorkbook } from "@/lib/workbook/validate";
import { baselineSheetEdits, nextSheetEdits } from "@/lib/sheet-edits";
import { recordActivity } from "@/lib/activity-log";

export const runtime = "nodejs";

const MAX_JSON_BYTES = 60_000_000;
const MAX_STORED_BYTES = 15 * 1024 * 1024;

type ChunkDocument = {
  _id: string;
  workspaceId: string;
  fileId: string;
  index: number;
  total: number;
  contentGzip: Binary;
  updatedAt: Date;
};

function fail(message: string, status: number) {
  return NextResponse.json({ error: message }, { status });
}

function readWorkbook(document: TeamWorkspaceDocument | null): Workbook | null {
  if (!document?.workbookGzip) return null;
  const json = gunzipSync(document.workbookGzip.value(), { maxOutputLength: MAX_JSON_BYTES }).toString("utf8");
  const workbook = parseWorkbook(JSON.parse(json));
  if (!workbook) throw new Error("A saved workbook is invalid; nothing was published.");
  return workbook;
}

/** Stable ids, so publishing the same file again replaces the team copy instead of adding another. */
function publishedId(email: string, id: string) {
  return `pub-${createHash("sha256").update(`${email}\n${id}`).digest("hex").slice(0, 40)}`;
}

function uniqueName(base: string, taken: Set<string>) {
  const trimmed = base.slice(0, 90);
  let name = trimmed;
  for (let n = 2; taken.has(name.toLowerCase()); n++) name = `${trimmed} (${n})`;
  taken.add(name.toLowerCase());
  return name;
}

/**
 * Copies one of the signed-in member's files, with its sheets and original
 * contents, into the shared team workspace. Publishing again replaces the copy.
 */
export async function POST(request: Request) {
  const session = await getTeamSession();
  if (!session) return fail("Sign in to publish files.", 401);
  if (isTeamAccount(session.email)) return fail("Files in the team login are already on the team screen.", 400);

  const body = (await request.json().catch(() => null)) as { fileId?: unknown } | null;
  const fileId = body?.fileId;
  if (typeof fileId !== "string" || !/^[a-zA-Z0-9-]{1,80}$/.test(fileId)) return fail("Choose a file to publish.", 400);

  try {
    const db = await getMongoDb();
    const workspaces = db.collection<TeamWorkspaceDocument>("workspaces");
    const chunks = db.collection<ChunkDocument>("csv_file_chunks");
    const memberId = teamWorkspaceId(session.email);
    const teamId = await teamWorkspaceIdSeeded(db);

    const member = await workspaces.findOne({ _id: memberId });
    const file = member?.files?.find((item) => item.id === fileId);
    if (!member || !file) return fail("That file is not in your workspace.", 404);
    const memberWorkbook = readWorkbook(member);
    const sourceSheets = file.sheetIds
      .map((id) => memberWorkbook?.sheets.find((sheet) => sheet.id === id))
      .filter((sheet): sheet is Sheet => !!sheet);
    if (!sourceSheets.length) return fail("This file's sheets were removed from your workbook, so there is nothing to publish.", 409);

    const teamFileId = publishedId(session.email, file.id);
    const earlier = (await workspaces.findOne({ _id: teamId }, { projection: { files: 1 } }))?.files?.find(
      (item) => item.id === teamFileId,
    );

    // Save the sheets with an optimistic revision check, retrying if the team edits at the same time.
    let publishedSheetIds: string[] = [];
    let saved = false;
    for (let attempt = 0; attempt < 5 && !saved; attempt++) {
      const team = await workspaces.findOne({ _id: teamId });
      const teamWorkbook = readWorkbook(team);
      const previous = team?.files?.find((item) => item.id === teamFileId);
      const replaced = new Set(previous?.sheetIds ?? []);
      const base: Workbook = teamWorkbook ?? { ...createWorkbook(randomUUID(), randomUUID(), new Date().toISOString()), sheets: [] };
      const kept = base.sheets.filter((sheet) => !replaced.has(sheet.id));
      const taken = new Set(kept.map((sheet) => sheet.name.toLowerCase()));
      const copies = sourceSheets.map((sheet) => ({
        ...structuredClone(sheet),
        id: publishedId(session.email, sheet.id),
        // Plain sheet names: who added or edited a sheet shows above the grid.
        name: uniqueName(sheet.name, taken),
      }));
      publishedSheetIds = copies.map((sheet) => sheet.id);
      const next = parseWorkbook({
        ...base,
        sheets: [...kept, ...copies],
        activeSheetId: kept.some((sheet) => sheet.id === base.activeSheetId) ? base.activeSheetId : copies[0].id,
        updatedAt: new Date().toISOString(),
      });
      if (!next) return fail("The team workbook would be too large with this file. Remove some team sheets first.", 413);
      const compressed = gzipSync(Buffer.from(JSON.stringify(next)));
      if (compressed.byteLength > MAX_STORED_BYTES) return fail("The team workbook would be too large with this file.", 413);

      const sheetEdits = nextSheetEdits(
        team?.sheetEdits ?? baselineSheetEdits(teamWorkbook?.sheets ?? []),
        next.sheets,
        session.email,
        new Date().toISOString(),
      );
      const revision = team?.revision ?? 0;
      try {
        const result = await workspaces.updateOne(
          revision === 0 ? { _id: teamId, $or: [{ revision: 0 }, { revision: { $exists: false } }] } : { _id: teamId, revision },
          {
            $set: {
              workbookGzip: new Binary(compressed),
              workbookId: next.id,
              cellCount: next.sheets.reduce((count, sheet) => count + Object.keys(sheet.cells).length, 0),
              sheetEdits,
              revision: revision + 1,
              updatedAt: new Date(),
            },
          },
          { upsert: revision === 0 },
        );
        saved = result.matchedCount > 0 || result.upsertedCount > 0;
      } catch (error) {
        if ((error as { code?: unknown })?.code !== 11000) throw error;
      }
    }
    if (!saved) return fail("The team workbook kept changing while publishing. Try again.", 409);

    // Replace the file's original contents in the team workspace.
    await chunks.deleteMany({ workspaceId: teamId, fileId: teamFileId });
    let contentStored = false;
    for await (const chunk of chunks.find({ workspaceId: memberId, fileId: file.id })) {
      await chunks.insertOne({
        ...chunk,
        _id: `${teamId}:${teamFileId}:${chunk.index}`,
        workspaceId: teamId,
        fileId: teamFileId,
        updatedAt: new Date(),
      });
      contentStored = true;
    }

    const now = new Date().toISOString();
    const record: WorkbookFileRecord = {
      id: teamFileId,
      name: file.name,
      kind: file.kind,
      sizeBytes: file.sizeBytes,
      sheetIds: publishedSheetIds,
      uploadedAt: now,
      ...(file.contentHash ? { contentHash: file.contentHash } : {}),
      contentStored: contentStored && file.contentStored !== false,
      publishedBy: session.email,
      publishedAt: now,
      firstPublishedAt: earlier?.firstPublishedAt ?? earlier?.publishedAt ?? now,
    };
    await workspaces.updateOne({ _id: teamId }, { $pull: { files: { id: teamFileId } } });
    await workspaces.updateOne({ _id: teamId }, { $push: { files: record }, $set: { updatedAt: new Date() } });
    // Mark the member's draft as live, so their list can show it.
    await workspaces.updateOne({ _id: memberId, "files.id": file.id }, { $set: { "files.$.liveAt": now } });

    after(() =>
      recordActivity(db, [{
        at: new Date(now),
        who: session.email,
        action: earlier ? "updated live copy" : "went live",
        file: file.name,
        fileId: teamFileId,
        summary: `${session.email} ${earlier ? "updated the live copy of" : "put"} "${file.name}"${earlier ? "" : " live on the team sheets"} (${sourceSheets.map((sheet) => sheet.name).join(", ")})`,
      }]),
    );
    return NextResponse.json({ ok: true, file: record, liveAt: now, updated: !!earlier });
  } catch (error) {
    if (!(error instanceof MongoConfigurationError)) logMongoError("api/publish", error);
    return fail(describeMongoError(error) ?? "Could not publish the file. Try again shortly.", 503);
  }
}

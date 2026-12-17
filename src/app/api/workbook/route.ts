import { gunzipSync, gzipSync } from "node:zlib";
import { Binary, type Db } from "mongodb";
import { after, NextResponse } from "next/server";
import { getTeamSession } from "@/lib/auth";
import {
  describeMongoError,
  getMongoDb,
  logMongoError,
  MongoConfigurationError,
  sharedWorkspaceId,
  teamViewOnlyResponse,
  workspaceIdForRequest,
  type TeamWorkspaceDocument,
} from "@/lib/mongodb";
import { parseWorkbook } from "@/lib/workbook/validate";
import type { Workbook } from "@/lib/workbook/types";
import { baselineSheetEdits, nextSheetEdits, type SheetEdit } from "@/lib/sheet-edits";
import { recordActivity, workbookActivity } from "@/lib/activity-log";

export const runtime = "nodejs";

const MAX_COMPRESSED_BYTES = 4_300_000;
const MAX_JSON_BYTES = 60_000_000;
const MAX_STORED_BYTES = 15 * 1024 * 1024;
const WORKSPACE_COLLECTION = "workspaces";

/**
 * Sends gzipped JSON as plain bytes that the browser decompresses itself. A
 * Content-Encoding header is not used because Next.js and hosting proxies
 * compress or rewrite such responses again, which left them unreadable.
 */
function compressedJsonResponse(value: unknown, status = 200) {
  const body = gzipSync(Buffer.from(JSON.stringify(value)));
  return new NextResponse(body, {
    status,
    headers: {
      "Cache-Control": "no-store, no-transform",
      "Content-Type": "application/octet-stream",
      "X-Body-Encoding": "gzip",
    },
  });
}

/**
 * Sends the saved workbook without re-reading it cell by cell: it was checked
 * when it was saved, and the browser checks it again on arrival. Same reply
 * shape as compressedJsonResponse, so open tabs on older versions keep working.
 */
function storedWorkbookResponse(document: TeamWorkspaceDocument | null) {
  const revision = document?.revision ?? 0;
  const json = document?.workbookGzip
    ? gunzipSync(document.workbookGzip.value(), { maxOutputLength: MAX_JSON_BYTES }).toString("utf8")
    : "null";
  const body = gzipSync(Buffer.from(`{"workbook":${json},"revision":${JSON.stringify(revision)}}`), { level: 1 });
  return new NextResponse(body, {
    headers: {
      "Cache-Control": "no-store, no-transform",
      "Content-Type": "application/octet-stream",
      "X-Body-Encoding": "gzip",
    },
  });
}

async function workbookConflictResponse(db: Db, workspaceId: string) {
  const document = await db.collection<TeamWorkspaceDocument>(WORKSPACE_COLLECTION).findOne({ _id: workspaceId });
  const workbook = document?.workbookGzip ? await readStoredWorkbook(document) : null;
  return compressedJsonResponse({
    error: "Another user saved this workbook first.",
    workbook,
    revision: document?.revision ?? 0,
  }, 409);
}

async function readRequestBody(request: Request): Promise<unknown> {
  const contentLength = Number(request.headers.get("content-length") ?? 0);
  if (contentLength > MAX_COMPRESSED_BYTES) throw new RangeError("too-large");

  const body = await request.arrayBuffer();
  if (body.byteLength > MAX_COMPRESSED_BYTES) throw new RangeError("too-large");

  let bytes = new Uint8Array(body);
  if (request.headers.get("x-body-encoding") === "gzip") {
    const reader = new Blob([body]).stream().pipeThrough(new DecompressionStream("gzip")).getReader();
    const chunks: Uint8Array[] = [];
    let size = 0;
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      size += value.byteLength;
      if (size > MAX_JSON_BYTES) {
        await reader.cancel();
        throw new RangeError("too-large");
      }
      chunks.push(value);
    }
    bytes = new Uint8Array(size);
    let offset = 0;
    for (const chunk of chunks) {
      bytes.set(chunk, offset);
      offset += chunk.byteLength;
    }
  } else if (bytes.byteLength > MAX_JSON_BYTES) {
    throw new RangeError("too-large");
  }

  return JSON.parse(new TextDecoder().decode(bytes));
}

async function readStoredWorkbook(document: TeamWorkspaceDocument): Promise<Workbook> {
  if (!document.workbookGzip) throw new Error("Stored workbook is missing.");
  const compressed = document.workbookGzip.value();
  const json = gunzipSync(compressed, { maxOutputLength: MAX_JSON_BYTES }).toString("utf8");
  const workbook = parseWorkbook(JSON.parse(json));
  if (!workbook) throw new Error("Stored workbook is invalid.");
  return workbook;
}

function countCells(workbook: Workbook) {
  return workbook.sheets.reduce((total, sheet) => total + Object.keys(sheet.cells).length, 0);
}

function databaseErrorResponse(error: unknown, action: "load" | "save") {
  if (!(error instanceof MongoConfigurationError)) logMongoError(`api/workbook ${action}`, error);
  return NextResponse.json(
    { error: describeMongoError(error) ?? `Could not ${action} the shared workbook. Check the MongoDB server configuration.` },
    { status: 503 },
  );
}

export async function GET(request: Request) {
  const session = await getTeamSession();
  if (!session) {
    return NextResponse.json({ error: "Sign in to load the team workbook." }, { status: 401 });
  }

  try {
    const db = await getMongoDb();
    const workspaceId = await workspaceIdForRequest(db, session.email, request.url, "read");
    if (!workspaceId) return teamViewOnlyResponse();
    const document = await db.collection<TeamWorkspaceDocument>(WORKSPACE_COLLECTION).findOne({ _id: workspaceId });
    return storedWorkbookResponse(document);
  } catch (error) {
    return databaseErrorResponse(error, "load");
  }
}

export async function PUT(request: Request) {
  const session = await getTeamSession();
  if (!session) {
    return NextResponse.json({ error: "Sign in to save the team workbook." }, { status: 401 });
  }

  let body: unknown;
  try {
    body = await readRequestBody(request);
  } catch (error) {
    if (error instanceof RangeError) {
      return NextResponse.json({ error: "The workbook is too large to save." }, { status: 413 });
    }
    if (error instanceof SyntaxError || error instanceof TypeError) {
      return NextResponse.json({ error: "The workbook request is invalid." }, { status: 400 });
    }
    throw error;
  }

  const workbook = parseWorkbook(body);
  if (!workbook) {
    return NextResponse.json({ error: "The workbook data is invalid." }, { status: 400 });
  }

  const compressed = gzipSync(Buffer.from(JSON.stringify(workbook)));
  if (compressed.byteLength > MAX_STORED_BYTES) {
    return NextResponse.json(
      { error: "This workbook is too large for MongoDB storage. Remove unused data and try again." },
      { status: 413 },
    );
  }

  const cellCount = countCells(workbook);
  const revisionValue = request.headers.get("x-workbook-revision") ?? "";
  if (!/^\d+$/.test(revisionValue) || !Number.isSafeInteger(Number(revisionValue))) {
    return NextResponse.json({ error: "A valid workbook revision is required to save." }, { status: 400 });
  }
  const expectedRevision = Number(revisionValue);
  const allowEmptyReplacement = request.headers.get("x-overwrite-workbook") === "true";
  if (expectedRevision >= Number.MAX_SAFE_INTEGER) {
    return NextResponse.json({ error: "The workbook revision is exhausted. Contact the administrator." }, { status: 409 });
  }
  try {
    const db = await getMongoDb();
    const workspaceId = await workspaceIdForRequest(db, session.email, request.url, "write");
    if (!workspaceId) return teamViewOnlyResponse();
    const collection = db.collection<TeamWorkspaceDocument>(WORKSPACE_COLLECTION);

    // Never let a brand-new empty workbook (for example from a browser that could not read
    // the saved one) replace a saved workbook that has data. Edits keep the workbook id, so
    // clearing cells in the real workbook is still saved.
    if (cellCount === 0) {
      const existing = await collection.findOne(
        { _id: workspaceId },
        { projection: { workbookId: 1, cellCount: 1, workbookGzip: 1 } },
      );
      if (existing?.workbookGzip) {
        let storedId = existing.workbookId;
        let storedCells = existing.cellCount;
        if (storedId === undefined || storedCells === undefined) {
          const stored = await readStoredWorkbook(existing as TeamWorkspaceDocument).catch(() => null);
          storedId = stored?.id;
          storedCells = stored ? countCells(stored) : 0;
        }
        if (!allowEmptyReplacement && storedId && storedId !== workbook.id && (storedCells ?? 0) > 0) {
          return workbookConflictResponse(db, workspaceId);
        }
      }
    }

    // Record who changed which sheet, comparing with the previous save. For the
    // team sheets also keep the previous copy, to log exactly what changed.
    const isTeamSheets = workspaceId === sharedWorkspaceId();
    const previous = await collection.findOne(
      { _id: workspaceId },
      { projection: isTeamSheets ? { sheetEdits: 1, workbookGzip: 1 } : { sheetEdits: 1 } },
    );
    let previousEdits: SheetEdit[] = previous?.sheetEdits ?? [];
    if (previous && !previous.sheetEdits) {
      // Saved before edits were tracked: start from the stored sheets so unchanged ones aren't credited.
      const stored = await collection.findOne({ _id: workspaceId }, { projection: { workbookGzip: 1 } });
      const storedWorkbook = stored?.workbookGzip ? await readStoredWorkbook(stored as TeamWorkspaceDocument).catch(() => null) : null;
      previousEdits = storedWorkbook ? baselineSheetEdits(storedWorkbook.sheets) : [];
    }
    const sheetEdits = nextSheetEdits(previousEdits, workbook.sheets, session.email, new Date().toISOString());

    try {
      const saved = await collection.updateOne(
        expectedRevision === 0
          ? { _id: workspaceId, $or: [{ revision: 0 }, { revision: { $exists: false } }] }
          : { _id: workspaceId, revision: expectedRevision },
        {
          $set: {
            workbookGzip: new Binary(compressed),
            workbookId: workbook.id,
            cellCount,
            sheetEdits,
            revision: expectedRevision + 1,
            updatedAt: new Date(),
          },
        },
        { upsert: expectedRevision === 0 },
      );
      if (saved.matchedCount === 0 && saved.upsertedCount === 0) {
        const current = await collection.findOne({ _id: workspaceId });
        if (current?.workbookGzip) {
          const currentWorkbook = await readStoredWorkbook(current);
          if (JSON.stringify(currentWorkbook) === JSON.stringify(workbook)) {
            return NextResponse.json({ revision: current.revision ?? 0 });
          }
        }
        return workbookConflictResponse(db, workspaceId);
      }
    } catch (error) {
      if ((error as { code?: unknown })?.code !== 11000) throw error;
      const current = await collection.findOne({ _id: workspaceId });
      if (current?.workbookGzip) {
        const currentWorkbook = await readStoredWorkbook(current);
        if (JSON.stringify(currentWorkbook) === JSON.stringify(workbook)) {
          return NextResponse.json({ revision: current.revision ?? 0 });
        }
      }
      return workbookConflictResponse(db, workspaceId);
    }
    if (isTeamSheets) {
      // After the reply: write who changed what to activity_log.
      const previousGzip = previous?.workbookGzip;
      const who = session.email;
      const at = new Date();
      after(async () => {
        let before: Workbook | null = null;
        try {
          before = previousGzip
            ? (JSON.parse(gunzipSync(previousGzip.value(), { maxOutputLength: MAX_JSON_BYTES }).toString("utf8")) as Workbook)
            : null;
        } catch {
          before = null;
        }
        await recordActivity(db, workbookActivity(before, workbook, who, at));
      });
    }
    return NextResponse.json({ revision: expectedRevision + 1 });
  } catch (error) {
    return databaseErrorResponse(error, "save");
  }
}

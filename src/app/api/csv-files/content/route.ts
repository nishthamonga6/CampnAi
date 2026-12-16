import { gunzipSync, gzipSync } from "node:zlib";
import { Binary } from "mongodb";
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

export const runtime = "nodejs";

const WORKSPACE_COLLECTION = "workspaces";
const CHUNK_COLLECTION = "csv_file_chunks";
const MAX_CHUNK_BYTES = 1024 * 1024;
const MAX_CHUNKS = 50;

type CsvFileChunkDocument = {
  _id: string;
  workspaceId: string;
  fileId: string;
  index: number;
  total: number;
  contentGzip: Binary;
  updatedAt: Date;
};

function databaseErrorResponse(error: unknown) {
  if (!(error instanceof MongoConfigurationError)) logMongoError("api/csv-files/content save", error);
  return NextResponse.json(
    { error: describeMongoError(error) ?? "Could not save the uploaded file contents to MongoDB." },
    { status: 503 },
  );
}

export async function PUT(request: Request) {
  const session = await getTeamSession();
  if (!session) {
    return NextResponse.json({ error: "Sign in to save uploaded file contents." }, { status: 401 });
  }

  const fileId = request.headers.get("x-file-id") ?? "";
  const index = Number(request.headers.get("x-chunk-index"));
  const total = Number(request.headers.get("x-chunk-count"));
  if (
    !/^[a-zA-Z0-9-]{1,80}$/.test(fileId) ||
    !Number.isInteger(index) ||
    !Number.isInteger(total) ||
    total < 1 ||
    total > MAX_CHUNKS ||
    index < 0 ||
    index >= total
  ) {
    return NextResponse.json({ error: "The uploaded file chunk metadata is invalid." }, { status: 400 });
  }

  const body = await request.arrayBuffer();
  if (body.byteLength === 0 || body.byteLength > MAX_CHUNK_BYTES) {
    return NextResponse.json({ error: "The uploaded file chunk has an invalid size." }, { status: 413 });
  }

  try {
    const db = await getMongoDb();
    const workspaceId = await workspaceIdForRequest(db, session.email, request.url, "write");
    if (!workspaceId) return teamViewOnlyResponse();
    const workspaces = db.collection<TeamWorkspaceDocument>(WORKSPACE_COLLECTION);
    const workspace = await workspaces.findOne(
      { _id: workspaceId, "files.id": fileId },
      { projection: { files: 1 } },
    );
    const file = workspace?.files?.find((item) => item.id === fileId);
    if (!file) return NextResponse.json({ error: "The uploaded file record was not found." }, { status: 404 });

    const expectedTotal = Math.ceil(file.sizeBytes / MAX_CHUNK_BYTES);
    if (total !== expectedTotal) {
      return NextResponse.json({ error: "The uploaded file chunk count does not match the file size." }, { status: 400 });
    }

    const chunks = db.collection<CsvFileChunkDocument>(CHUNK_COLLECTION);
    const compressed = gzipSync(Buffer.from(body));
    await chunks.updateOne(
      { _id: `${workspaceId}:${fileId}:${index}` },
      {
        $set: {
          workspaceId,
          fileId,
          index,
          total,
          contentGzip: new Binary(compressed),
          updatedAt: new Date(),
        },
      },
      { upsert: true },
    );

    const complete = (await chunks.countDocuments({ workspaceId, fileId, total })) === total;
    if (complete) {
      await workspaces.updateOne(
        { _id: workspaceId, "files.id": fileId },
        { $set: { "files.$.contentStored": true, updatedAt: new Date() } },
      );
    }
    return NextResponse.json({ complete });
  } catch (error) {
    return databaseErrorResponse(error);
  }
}

/**
 * Returns the original uploaded file, rebuilt from its stored parts, so a sheet
 * that went missing from the workbook can be restored. Sent gzipped as plain
 * bytes (X-Body-Encoding: gzip) to stay under hosting response limits.
 */
export async function GET(request: Request) {
  const session = await getTeamSession();
  if (!session) {
    return NextResponse.json({ error: "Sign in to open uploaded files." }, { status: 401 });
  }
  const fileId = new URL(request.url).searchParams.get("id") ?? "";
  if (!/^[a-zA-Z0-9-]{1,80}$/.test(fileId)) {
    return NextResponse.json({ error: "The requested file is invalid." }, { status: 400 });
  }

  try {
    const db = await getMongoDb();
    const workspaceId = await workspaceIdForRequest(db, session.email, request.url, "read");
    if (!workspaceId) return teamViewOnlyResponse();
    const workspace = await db.collection<TeamWorkspaceDocument>(WORKSPACE_COLLECTION).findOne(
      { _id: workspaceId, "files.id": fileId },
      { projection: { files: 1 } },
    );
    const file = workspace?.files?.find((item) => item.id === fileId);
    if (!file) return NextResponse.json({ error: "This file is no longer in the shared workspace." }, { status: 404 });

    const chunks = await db
      .collection<CsvFileChunkDocument>(CHUNK_COLLECTION)
      .find({ workspaceId, fileId })
      .sort({ index: 1 })
      .toArray();
    const total = chunks[0]?.total ?? 0;
    if (!total || chunks.length !== total || chunks.some((chunk, i) => chunk.index !== i)) {
      return NextResponse.json(
        { error: `The original contents of ${file.name} were not fully saved. Delete it and upload the file again.` },
        { status: 404 },
      );
    }
    const original = Buffer.concat(chunks.map((chunk) => gunzipSync(chunk.contentGzip.value())));
    return new NextResponse(gzipSync(original), {
      headers: {
        "Cache-Control": "no-store, no-transform",
        "Content-Type": "application/octet-stream",
        "X-Body-Encoding": "gzip",
      },
    });
  } catch (error) {
    if (!(error instanceof MongoConfigurationError)) logMongoError("api/csv-files/content load", error);
    return NextResponse.json(
      { error: describeMongoError(error) ?? "Could not load the uploaded file from MongoDB." },
      { status: 503 },
    );
  }
}

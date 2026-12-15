import { gzipSync } from "node:zlib";
import { Binary } from "mongodb";
import { NextResponse } from "next/server";
import { getTeamSession } from "@/lib/auth";
import {
  getMongoDb,
  MongoConfigurationError,
  teamWorkspaceId,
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
  if (error instanceof MongoConfigurationError) {
    return NextResponse.json({ error: error.message }, { status: 503 });
  }
  console.error("[api/csv-files/content] MongoDB save failed", {
    name: error instanceof Error ? error.name : "UnknownError",
  });
  return NextResponse.json(
    { error: "Could not save the uploaded file contents to MongoDB." },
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

  const workspaceId = teamWorkspaceId(session.email);
  try {
    const db = await getMongoDb();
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

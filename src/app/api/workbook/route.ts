import { createHash } from "node:crypto";
import { gunzipSync, gzipSync } from "node:zlib";
import { Binary } from "mongodb";
import { NextResponse } from "next/server";
import { getTeamSession } from "@/lib/auth";
import { getMongoDb, MongoConfigurationError } from "@/lib/mongodb";
import { parseWorkbook } from "@/lib/workbook/validate";
import type { Workbook } from "@/lib/workbook/types";

export const runtime = "nodejs";

const MAX_COMPRESSED_BYTES = 4_300_000;
const MAX_JSON_BYTES = 60_000_000;
const MAX_STORED_BYTES = 15 * 1024 * 1024;
const WORKSPACE_COLLECTION = "workspaces";

type WorkspaceDocument = {
  _id: string;
  workbookGzip: Binary;
  updatedAt: Date;
};

function workspaceId(email: string) {
  return createHash("sha256").update(email.trim().toLowerCase()).digest("hex");
}

function compressedJsonResponse(value: unknown) {
  const body = gzipSync(Buffer.from(JSON.stringify(value)));
  return new NextResponse(body, {
    headers: {
      "Cache-Control": "no-store",
      "Content-Encoding": "gzip",
      "Content-Type": "application/json; charset=utf-8",
    },
  });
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

async function readStoredWorkbook(document: WorkspaceDocument): Promise<Workbook> {
  const compressed = document.workbookGzip.value();
  const json = gunzipSync(compressed, { maxOutputLength: MAX_JSON_BYTES }).toString("utf8");
  const workbook = parseWorkbook(JSON.parse(json));
  if (!workbook) throw new Error("Stored workbook is invalid.");
  return workbook;
}

function databaseErrorResponse(error: unknown, action: "load" | "save") {
  if (error instanceof MongoConfigurationError) {
    return NextResponse.json({ error: error.message }, { status: 503 });
  }
  console.error(`[api/workbook] MongoDB ${action} failed`, {
    name: error instanceof Error ? error.name : "UnknownError",
  });
  return NextResponse.json(
    { error: `Could not ${action} the shared workbook. Check the MongoDB server configuration.` },
    { status: 503 },
  );
}

export async function GET() {
  const session = await getTeamSession();
  if (!session) {
    return NextResponse.json({ error: "Sign in to load the team workbook." }, { status: 401 });
  }

  try {
    const collection = (await getMongoDb()).collection<WorkspaceDocument>(WORKSPACE_COLLECTION);
    const document = await collection.findOne({ _id: workspaceId(session.email) });
    const workbook = document ? await readStoredWorkbook(document) : null;
    return compressedJsonResponse({ workbook });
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

  try {
    const collection = (await getMongoDb()).collection<WorkspaceDocument>(WORKSPACE_COLLECTION);
    await collection.updateOne(
      { _id: workspaceId(session.email) },
      { $set: { workbookGzip: new Binary(compressed), updatedAt: new Date() } },
      { upsert: true },
    );
    return new NextResponse(null, { status: 204 });
  } catch (error) {
    return databaseErrorResponse(error, "save");
  }
}

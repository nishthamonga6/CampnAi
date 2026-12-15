import { gunzipSync, gzipSync } from "node:zlib";
import { Binary } from "mongodb";
import { NextResponse } from "next/server";
import { getTeamSession } from "@/lib/auth";
import {
  getMongoDb,
  MongoConfigurationError,
  teamWorkspaceId,
  type TeamWorkspaceDocument,
} from "@/lib/mongodb";
import type { ChatTurn } from "@/lib/workbook/store";

export const runtime = "nodejs";

const WORKSPACE_COLLECTION = "workspaces";
const MAX_TURNS = 40;
const MAX_CONTENT_LENGTH = 12_000;
const MAX_HISTORY_BYTES = 1_000_000;

function parseTurns(value: unknown): ChatTurn[] | null {
  if (!Array.isArray(value) || value.length > MAX_TURNS) return null;
  const turns: ChatTurn[] = [];
  for (const entry of value) {
    if (!entry || typeof entry !== "object") return null;
    const turn = entry as Partial<ChatTurn>;
    if (
      (turn.role !== "user" && turn.role !== "assistant") ||
      typeof turn.content !== "string" ||
      turn.content.length > MAX_CONTENT_LENGTH
    ) {
      return null;
    }
    if (
      turn.status !== undefined &&
      turn.status !== "applied" &&
      turn.status !== "preview" &&
      turn.status !== "failed" &&
      turn.status !== "none"
    ) {
      return null;
    }
    if (
      turn.changes !== undefined &&
      (!Array.isArray(turn.changes) ||
        turn.changes.length > 30 ||
        turn.changes.some((change) => typeof change !== "string" || change.length > 500))
    ) {
      return null;
    }
    turns.push({
      role: turn.role,
      content: turn.content,
      ...(turn.status ? { status: turn.status } : {}),
      ...(turn.changes ? { changes: turn.changes } : {}),
    });
  }
  return turns;
}

function databaseErrorResponse(error: unknown, action: "load" | "save") {
  if (error instanceof MongoConfigurationError) {
    return NextResponse.json({ error: error.message }, { status: 503 });
  }
  console.error(`[api/ai/history] MongoDB ${action} failed`, {
    name: error instanceof Error ? error.name : "UnknownError",
  });
  return NextResponse.json(
    { error: `Could not ${action} AI history. Check the MongoDB server configuration.` },
    { status: 503 },
  );
}

export async function GET() {
  const session = await getTeamSession();
  if (!session) {
    return NextResponse.json({ error: "Sign in to load AI history." }, { status: 401 });
  }

  try {
    const collection = (await getMongoDb()).collection<TeamWorkspaceDocument>(WORKSPACE_COLLECTION);
    const workspace = await collection.findOne(
      { _id: teamWorkspaceId(session.email) },
      { projection: { chatGzip: 1 } },
    );
    if (!workspace?.chatGzip) {
      return NextResponse.json({ turns: [] }, { headers: { "Cache-Control": "no-store" } });
    }
    const json = gunzipSync(workspace.chatGzip.value(), { maxOutputLength: MAX_HISTORY_BYTES }).toString("utf8");
    const turns = parseTurns(JSON.parse(json));
    if (!turns) throw new Error("Stored AI history is invalid.");
    return NextResponse.json({ turns }, { headers: { "Cache-Control": "no-store" } });
  } catch (error) {
    return databaseErrorResponse(error, "load");
  }
}

export async function PUT(request: Request) {
  const session = await getTeamSession();
  if (!session) {
    return NextResponse.json({ error: "Sign in to save AI history." }, { status: 401 });
  }

  let body: unknown;
  try {
    body = await request.json();
  } catch {
    return NextResponse.json({ error: "The AI history request is not valid JSON." }, { status: 400 });
  }
  const turns = body && typeof body === "object" ? parseTurns((body as { turns?: unknown }).turns) : null;
  if (!turns) {
    return NextResponse.json({ error: "The AI history data is invalid." }, { status: 400 });
  }
  const compressed = gzipSync(Buffer.from(JSON.stringify(turns)));
  if (compressed.byteLength > MAX_HISTORY_BYTES) {
    return NextResponse.json({ error: "The AI history is too large to save." }, { status: 413 });
  }

  try {
    const collection = (await getMongoDb()).collection<TeamWorkspaceDocument>(WORKSPACE_COLLECTION);
    await collection.updateOne(
      { _id: teamWorkspaceId(session.email) },
      { $set: { chatGzip: new Binary(compressed), updatedAt: new Date() } },
      { upsert: true },
    );
    return new NextResponse(null, { status: 204 });
  } catch (error) {
    return databaseErrorResponse(error, "save");
  }
}

import "server-only";
import { createHash } from "node:crypto";
import { Binary, MongoClient, type Db } from "mongodb";
import { isTeamAccount } from "@/lib/account-auth";
import type { WorkbookFileRecord } from "@/lib/workbook/types";
import type { SheetEdit } from "@/lib/sheet-edits";

export type TeamWorkspaceDocument = {
  _id: string;
  workbookGzip?: Binary;
  /** Id and cell count of the stored workbook, used to refuse accidental empty overwrites. */
  workbookId?: string;
  cellCount?: number;
  revision?: number;
  chatGzip?: Binary;
  files?: WorkbookFileRecord[];
  /** Who last changed each sheet (see lib/sheet-edits). */
  sheetEdits?: SheetEdit[];
  updatedAt: Date;
};

export type WorkspaceScope = "personal" | "shared";

type CsvFileChunkDocument = {
  _id: string;
  workspaceId: string;
  fileId: string;
  index: number;
  total: number;
  contentGzip: Binary;
  updatedAt: Date;
};

export class MongoConfigurationError extends Error {
  constructor() {
    super("MongoDB is not configured. Add MONGODB_URI to the server environment, then redeploy. MONGODB_DB defaults to campnai.");
    this.name = "MongoConfigurationError";
  }
}

type MongoGlobal = typeof globalThis & {
  campnaiMongoClientPromise?: Promise<MongoClient>;
  campnaiMongoFailure?: { at: number; error: unknown };
};

const globalForMongo = globalThis as MongoGlobal;

/** After a failed connection, fail fast for this long instead of waiting on every request. */
const FAILURE_COOLDOWN_MS = 30_000;
const CONNECT_TIMEOUT_MS = 5_000;

export function teamWorkspaceId(email: string) {
  return createHash("sha256").update(email.trim().toLowerCase()).digest("hex");
}

export function sharedWorkspaceId() {
  return teamWorkspaceId("campnai:shared:main");
}

export const TEAM_VIEW_ONLY_MESSAGE = "You can't change this in the team sheets.";

/** The reply for a member who tries to change the team workspace. */
export function teamViewOnlyResponse() {
  return Response.json({ error: TEAM_VIEW_ONLY_MESSAGE }, { status: 403 });
}

/**
 * Picks the workspace for a request from the signed-in email, never from who
 * the request claims to be:
 * - the team login always uses the shared team workspace;
 * - any other account uses its own drafts workspace, or, with ?scope=team, the
 *   team workspace, which members can also edit (each change is credited to them).
 */
export async function workspaceIdForRequest(
  db: Db,
  email: string,
  url: string,
  // Kept for callers; members may now read and edit the team sheets.
  // eslint-disable-next-line @typescript-eslint/no-unused-vars
  _access: "read" | "write",
): Promise<string | null> {
  if (!isTeamAccount(email) && new URL(url).searchParams.get("scope") !== "team") return teamWorkspaceId(email);
  return teamWorkspaceIdSeeded(db);
}

// Once the team workspace is known to exist, later requests skip the lookup.
let teamWorkspaceKnown = false;

/** The shared team workspace id, first copying the legacy team account's data into it if needed. */
export async function teamWorkspaceIdSeeded(db: Db): Promise<string> {
  const destinationId = sharedWorkspaceId();
  if (teamWorkspaceKnown) return destinationId;
  const workspaces = db.collection<TeamWorkspaceDocument>("workspaces");
  if (await workspaces.findOne({ _id: destinationId }, { projection: { _id: 1 } })) {
    teamWorkspaceKnown = true;
    return destinationId;
  }

  const ownerEmail = process.env.CAMPNAI_TEAM_EMAIL?.trim().toLowerCase();
  if (!ownerEmail || !ownerEmail.endsWith("@campnai.com")) return destinationId;
  const sourceId = teamWorkspaceId(ownerEmail);
  if (sourceId === destinationId) return destinationId;
  const source = await workspaces.findOne({ _id: sourceId });
  if (!source) return destinationId;

  const sourceChunks = db.collection<CsvFileChunkDocument>("csv_file_chunks");
  const destinationChunks = db.collection<CsvFileChunkDocument>("csv_file_chunks");
  for await (const chunk of sourceChunks.find({ workspaceId: sourceId })) {
    const id = `${destinationId}:${chunk.fileId}:${chunk.index}`;
    await destinationChunks.updateOne(
      { _id: id },
      { $setOnInsert: { ...chunk, _id: id, workspaceId: destinationId } },
      { upsert: true },
    );
  }

  try {
    await workspaces.insertOne({
      _id: destinationId,
      ...(source.workbookGzip ? { workbookGzip: source.workbookGzip } : {}),
      ...(source.workbookId ? { workbookId: source.workbookId } : {}),
      ...(source.cellCount !== undefined ? { cellCount: source.cellCount } : {}),
      ...(source.files ? { files: source.files } : {}),
      updatedAt: source.updatedAt,
    });
  } catch (error) {
    if ((error as { code?: unknown })?.code !== 11000) throw error;
  }
  return destinationId;
}

export async function getMongoDb(): Promise<Db> {
  const uri = process.env.MONGODB_URI?.trim();
  if (!uri) throw new MongoConfigurationError();

  const failure = globalForMongo.campnaiMongoFailure;
  if (failure && Date.now() - failure.at < FAILURE_COOLDOWN_MS) throw failure.error;

  let clientPromise = globalForMongo.campnaiMongoClientPromise;
  if (!clientPromise) {
    clientPromise = new MongoClient(uri, {
      maxPoolSize: 5,
      serverSelectionTimeoutMS: CONNECT_TIMEOUT_MS,
      connectTimeoutMS: CONNECT_TIMEOUT_MS,
    }).connect();
    globalForMongo.campnaiMongoClientPromise = clientPromise;
  }

  try {
    const client = await clientPromise;
    delete globalForMongo.campnaiMongoFailure;
    return client.db(process.env.MONGODB_DB?.trim() || "campnai");
  } catch (error) {
    if (globalForMongo.campnaiMongoClientPromise === clientPromise) {
      delete globalForMongo.campnaiMongoClientPromise;
      globalForMongo.campnaiMongoFailure = { at: Date.now(), error };
    }
    throw error;
  }
}

/** Turns a MongoDB failure into a message that says what to fix. Never includes credentials. */
export function describeMongoError(error: unknown): string | null {
  if (error instanceof MongoConfigurationError) return error.message;
  if (!(error instanceof Error)) return null;
  const code = (error as { code?: unknown }).code;
  const text = `${error.name} ${error.message}`;
  if (code === 18 || code === 8000 || /bad auth|authentication failed/i.test(text)) {
    return "MongoDB rejected the username or password in MONGODB_URI. Check the database user in Atlas → Database Access, update MONGODB_URI on Vercel, then redeploy.";
  }
  if (error.name === "MongoParseError" || /invalid scheme|invalid connection string/i.test(text)) {
    return "MONGODB_URI is not a valid MongoDB connection string. Copy it again from Atlas → Connect → Drivers, then redeploy.";
  }
  if (/ENOTFOUND|querySrv|EREFUSED/i.test(text)) {
    return "The MongoDB host in MONGODB_URI could not be found. Copy the connection string again from Atlas → Connect → Drivers, then redeploy.";
  }
  if (/MongoServerSelectionError|MongoNetwork|timed out|ECONNREFUSED|ETIMEDOUT/i.test(text)) {
    return "The server cannot reach MongoDB. In MongoDB Atlas → Network Access, allow access from anywhere (0.0.0.0/0), because Vercel's IP addresses change, and check that the cluster is not paused.";
  }
  return null;
}

/** Logs a MongoDB failure with enough detail to diagnose it, with any connection-string credentials removed. */
export function logMongoError(scope: string, error: unknown) {
  const message = error instanceof Error ? error.message : String(error);
  console.error(`[${scope}] MongoDB failed`, {
    name: error instanceof Error ? error.name : "UnknownError",
    code: (error as { code?: unknown } | null)?.code,
    message: message.replace(/mongodb(\+srv)?:\/\/[^@\s]*@/gi, "mongodb$1://<credentials>@").slice(0, 500),
  });
}

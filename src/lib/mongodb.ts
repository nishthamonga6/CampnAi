import "server-only";
import { createHash } from "node:crypto";
import { Binary, MongoClient, type Db } from "mongodb";
import type { WorkbookFileRecord } from "@/lib/workbook/types";

export type TeamWorkspaceDocument = {
  _id: string;
  workbookGzip?: Binary;
  /** Id and cell count of the stored workbook, used to refuse accidental empty overwrites. */
  workbookId?: string;
  cellCount?: number;
  chatGzip?: Binary;
  files?: WorkbookFileRecord[];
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

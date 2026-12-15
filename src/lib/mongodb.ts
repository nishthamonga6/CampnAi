import "server-only";
import { createHash } from "node:crypto";
import { Binary, MongoClient, type Db } from "mongodb";
import type { WorkbookFileRecord } from "@/lib/workbook/types";

export type TeamWorkspaceDocument = {
  _id: string;
  workbookGzip?: Binary;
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
};

const globalForMongo = globalThis as MongoGlobal;

export function teamWorkspaceId(email: string) {
  return createHash("sha256").update(email.trim().toLowerCase()).digest("hex");
}

export async function getMongoDb(): Promise<Db> {
  const uri = process.env.MONGODB_URI?.trim();
  if (!uri) throw new MongoConfigurationError();

  let clientPromise = globalForMongo.campnaiMongoClientPromise;
  if (!clientPromise) {
    clientPromise = new MongoClient(uri, {
      maxPoolSize: 5,
      serverSelectionTimeoutMS: 8_000,
    }).connect();
    globalForMongo.campnaiMongoClientPromise = clientPromise;
  }

  try {
    const client = await clientPromise;
    return client.db(process.env.MONGODB_DB?.trim() || "campnai");
  } catch (error) {
    if (globalForMongo.campnaiMongoClientPromise === clientPromise) {
      delete globalForMongo.campnaiMongoClientPromise;
    }
    throw error;
  }
}

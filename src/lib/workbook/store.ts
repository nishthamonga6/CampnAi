import { gzipJson } from "@/lib/gzip-json";
import { parseWorkbook } from "./validate.ts";
import type { Workbook } from "./types.ts";

export type ChatTurn = {
  role: "user" | "assistant";
  content: string;
  changes?: string[];
  status?: "applied" | "preview" | "failed" | "none";
};

export interface WorkbookStore {
  load(): Promise<Workbook | null>;
  save(workbook: Workbook): Promise<void>;
  loadChat(): Promise<ChatTurn[]>;
  saveChat(turns: ChatTurn[]): Promise<void>;
}

const DB_NAME = "campnai";
const STORE = "workspace";

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = () => {
      request.result.createObjectStore(STORE);
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function withStore<T>(mode: IDBTransactionMode, run: (store: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  const db = await openDb();
  try {
    return await new Promise<T>((resolve, reject) => {
      const tx = db.transaction(STORE, mode);
      const request = run(tx.objectStore(STORE));
      tx.oncomplete = () => resolve(request.result);
      tx.onerror = () => reject(tx.error);
      tx.onabort = () => reject(tx.error);
    });
  } finally {
    db.close();
  }
}

/** Browser backup and chat storage scoped to the signed-in account. */
export function createBrowserStore(accountKey: string): WorkbookStore {
  const workbookKey = `workbook:${accountKey}`;
  const chatKey = `chat:${accountKey}`;
  return {
    async load() {
      const value = await withStore<unknown>("readonly", (s) => s.get(workbookKey));
      return (value as Workbook | undefined) ?? null;
    },
    async save(workbook) {
      await withStore("readwrite", (s) => s.put(workbook, workbookKey));
    },
    async loadChat() {
      const value = await withStore<unknown>("readonly", (s) => s.get(chatKey));
      return Array.isArray(value) ? (value as ChatTurn[]) : [];
    },
    async saveChat(turns) {
      await withStore("readwrite", (s) => s.put(turns.slice(-40), chatKey));
    },
  };
}

async function saveRemote(workbook: Workbook) {
  const body = await gzipJson(workbook);
  const response = await fetch("/api/workbook", {
    method: "PUT",
    headers: {
      "Content-Type": "application/octet-stream",
      "X-Body-Encoding": "gzip",
    },
    body,
  });
  if (response.ok) return;
  const result = (await response.json().catch(() => ({}))) as { error?: string };
  throw new Error(result.error ?? "The team workbook could not be saved to MongoDB.");
}

/** MongoDB is authoritative for the shared workbook; IndexedDB remains a backup. */
export function createTeamStore(accountKey: string): WorkbookStore {
  const browserStore = createBrowserStore(accountKey);
  return {
    async load() {
      const response = await fetch("/api/workbook", { cache: "no-store" });
      const result = (await response.json().catch(() => ({}))) as {
        workbook?: unknown;
        error?: string;
      };
      if (!response.ok) {
        throw new Error(result.error ?? "The shared workbook could not be loaded from MongoDB.");
      }

      if (result.workbook !== null && result.workbook !== undefined) {
        const workbook = parseWorkbook(result.workbook);
        if (!workbook) {
          throw new Error("MongoDB returned an invalid saved workbook. No local data was changed.");
        }
        await browserStore.save(workbook);
        return workbook;
      }

      const legacyWorkbook = await browserStore.load();
      if (!legacyWorkbook) return null;
      const workbook = parseWorkbook(legacyWorkbook);
      if (!workbook) {
        throw new Error("The workbook saved in this browser is invalid. No data was uploaded.");
      }
      await saveRemote(workbook);
      return workbook;
    },
    async save(workbook) {
      await browserStore.save(workbook);
      await saveRemote(workbook);
    },
    loadChat: () => browserStore.loadChat(),
    saveChat: (turns) => browserStore.saveChat(turns),
  };
}

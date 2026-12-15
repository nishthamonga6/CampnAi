import { gzipJson } from "@/lib/gzip-json";
import { parseWorkbook } from "./validate.ts";
import type { Workbook, WorkbookFileRecord } from "./types.ts";

export type ChatTurn = {
  role: "user" | "assistant";
  content: string;
  changes?: string[];
  status?: "applied" | "preview" | "failed" | "none";
};

export interface WorkbookStore {
  load(): Promise<Workbook | null>;
  loadLocal(): Promise<Workbook | null>;
  save(workbook: Workbook): Promise<void>;
  listFiles(): Promise<WorkbookFileRecord[]>;
  listLocalFiles(): Promise<WorkbookFileRecord[]>;
  addFile(file: WorkbookFileRecord): Promise<void>;
  loadChat(): Promise<ChatTurn[]>;
  loadLocalChat(): Promise<ChatTurn[]>;
  saveLocalChat(turns: ChatTurn[]): Promise<void>;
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
  const filesKey = `files:${accountKey}`;
  const chatKey = `chat:${accountKey}`;
  return {
    async load() {
      const value = await withStore<unknown>("readonly", (s) => s.get(workbookKey));
      return (value as Workbook | undefined) ?? null;
    },
    async loadLocal() {
      return this.load();
    },
    async save(workbook) {
      await withStore("readwrite", (s) => s.put(workbook, workbookKey));
    },
    async listFiles() {
      const value = await withStore<unknown>("readonly", (s) => s.get(filesKey));
      return Array.isArray(value) ? (value as WorkbookFileRecord[]) : [];
    },
    async listLocalFiles() {
      return this.listFiles();
    },
    async addFile(file) {
      const files = await this.listFiles();
      const next = [file, ...files.filter((item) => item.id !== file.id)].slice(0, 200);
      await withStore("readwrite", (s) => s.put(next, filesKey));
    },
    async loadChat() {
      const value = await withStore<unknown>("readonly", (s) => s.get(chatKey));
      return Array.isArray(value) ? (value as ChatTurn[]) : [];
    },
    async loadLocalChat() {
      return this.loadChat();
    },
    async saveChat(turns) {
      await withStore("readwrite", (s) => s.put(turns.slice(-40), chatKey));
    },
    saveLocalChat: (turns) => withStore("readwrite", (s) => s.put(turns.slice(-40), chatKey)).then(() => undefined),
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

async function requestJson<T>(url: string, init?: RequestInit): Promise<T> {
  const response = await fetch(url, init);
  const result = (await response.json().catch(() => ({}))) as T & { error?: string };
  if (!response.ok) throw new Error(result.error ?? `The request to ${url} failed.`);
  return result;
}

export async function uploadOriginalFile(file: File, fileId: string): Promise<void> {
  const chunkSize = 1024 * 1024;
  const total = Math.ceil(file.size / chunkSize);
  for (let index = 0; index < total; index++) {
    const response = await fetch("/api/csv-files/content", {
      method: "PUT",
      headers: {
        "Content-Type": "application/octet-stream",
        "X-File-Id": fileId,
        "X-Chunk-Index": String(index),
        "X-Chunk-Count": String(total),
      },
      body: file.slice(index * chunkSize, Math.min(file.size, (index + 1) * chunkSize)),
    });
    const result = (await response.json().catch(() => ({}))) as { complete?: boolean; error?: string };
    if (!response.ok) throw new Error(result.error ?? `Could not save part ${index + 1} of ${file.name}.`);
    if (index === total - 1 && result.complete !== true) {
      throw new Error(`MongoDB did not confirm that all parts of ${file.name} were saved.`);
    }
  }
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
    loadLocal: () => browserStore.loadLocal(),
    async save(workbook) {
      await browserStore.save(workbook);
      await saveRemote(workbook);
    },
    async listFiles() {
      const result = await requestJson<{ files?: unknown }>("/api/csv-files", { cache: "no-store" });
      if (!Array.isArray(result.files)) throw new Error("MongoDB returned an invalid CSV file list.");
      const files = result.files as WorkbookFileRecord[];
      for (const file of files) await browserStore.addFile(file);
      return files;
    },
    listLocalFiles: () => browserStore.listLocalFiles(),
    async addFile(file) {
      await browserStore.addFile(file);
      await requestJson("/api/csv-files", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ file }),
      });
    },
    async loadChat() {
      const result = await requestJson<{ turns?: unknown }>("/api/ai/history", { cache: "no-store" });
      if (!Array.isArray(result.turns)) throw new Error("MongoDB returned an invalid AI history.");
      if (result.turns.length) {
        const turns = result.turns as ChatTurn[];
        await browserStore.saveChat(turns);
        return turns;
      }

      const legacyTurns = await browserStore.loadChat();
      if (legacyTurns.length) await this.saveChat(legacyTurns);
      return legacyTurns;
    },
    loadLocalChat: () => browserStore.loadLocalChat(),
    saveLocalChat: (turns) => browserStore.saveLocalChat(turns),
    async saveChat(turns) {
      const latest = turns.slice(-40);
      await browserStore.saveChat(latest);
      await requestJson("/api/ai/history", {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ turns: latest }),
      });
    },
  };
}

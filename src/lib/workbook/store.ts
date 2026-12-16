import { gzipJson } from "@/lib/gzip-json";
import { parseWorkbook } from "./validate.ts";
import type { Workbook, WorkbookFileRecord } from "./types.ts";

export type ChatTurn = {
  role: "user" | "assistant";
  content: string;
  changes?: string[];
  status?: "applied" | "preview" | "failed" | "undone" | "none";
};

export interface WorkbookStore {
  load(): Promise<Workbook | null>;
  loadLocal(): Promise<Workbook | null>;
  save(workbook: Workbook): Promise<void>;
  listFiles(): Promise<WorkbookFileRecord[]>;
  listLocalFiles(): Promise<WorkbookFileRecord[]>;
  addFile(file: WorkbookFileRecord): Promise<void>;
  removeFile(fileId: string): Promise<void>;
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
    async removeFile(fileId) {
      const files = await this.listFiles();
      await withStore("readwrite", (s) => s.put(files.filter((item) => item.id !== fileId), filesKey));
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


/** How long to stop calling the shared database after it was unreachable. */
const REMOTE_RETRY_MS = 60_000;
const REMOTE_TIMEOUT_MS = 15_000;

/** The shared database could not be reached; the change was kept in this browser. */
export class RemoteUnavailableError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "RemoteUnavailableError";
  }
}

class RemoteRequestError extends Error {
  constructor(
    message: string,
    readonly status: number,
  ) {
    super(message);
    this.name = "RemoteRequestError";
  }
}

async function readJson(response: Response): Promise<unknown> {
  if (response.headers.get("x-body-encoding") === "gzip" && response.body) {
    const text = await new Response(response.body.pipeThrough(new DecompressionStream("gzip"))).text();
    return JSON.parse(text);
  }
  return response.json();
}

async function requestJson<T>(url: string, init?: RequestInit): Promise<T> {
  const response = await fetch(url, init);
  if (response.status === 204) return {} as T;
  if (!response.ok) {
    const failure = (await response.json().catch(() => ({}))) as { error?: string };
    throw new RemoteRequestError(failure.error ?? `The request to ${url} failed.`, response.status);
  }
  try {
    return (await readJson(response)) as T;
  } catch {
    // Never treat an unreadable reply as empty data: that would overwrite the shared copy.
    throw new Error("The shared workspace sent a response that could not be read. Nothing was changed; reload the page.");
  }
}

function isUnavailable(error: unknown) {
  if (error instanceof RemoteRequestError) return error.status >= 500;
  // fetch rejects with TypeError on network failure, and with TimeoutError/AbortError on timeout.
  return error instanceof TypeError || (error instanceof DOMException && (error.name === "TimeoutError" || error.name === "AbortError"));
}

export async function uploadOriginalFile(file: File, fileId: string, scope: "personal" | "shared" = "personal"): Promise<void> {
  const chunkSize = 1024 * 1024;
  const total = Math.ceil(file.size / chunkSize);
  for (let index = 0; index < total; index++) {
    const response = await fetch(`/api/csv-files/content${scope === "shared" ? "?scope=shared" : ""}`, {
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

/**
 * MongoDB is authoritative for the shared workbook; IndexedDB keeps a copy so
 * the page opens instantly and keeps working when MongoDB is unreachable.
 * After a failure, remote calls are skipped for a minute instead of each
 * waiting for the server to time out.
 */
export function createTeamStore(accountKey: string, scope: "personal" | "shared" = "personal"): WorkbookStore {
  const scopedAccountKey = `${accountKey}:${scope}`;
  const browserStore = createBrowserStore(scopedAccountKey);
  const legacyBrowserStore = scope === "shared" ? createBrowserStore(accountKey) : null;
  let offline: { until: number; message: string } | null = null;
  let legacyMigration: Promise<Workbook | null> | null = null;
  // Set while this browser holds workbook changes the shared database has not received yet.
  const pendingKey = `pending:${scopedAccountKey}`;
  const scopeQuery = scope === "shared" ? "?scope=shared" : "";
  const setPending = (value: boolean) =>
    withStore<unknown>("readwrite", (s) => (value ? s.put(true, pendingKey) : s.delete(pendingKey)) as IDBRequest<unknown>).then(
      () => undefined,
      () => undefined,
    );
  const hasPending = () =>
    withStore<unknown>("readonly", (s) => s.get(pendingKey)).then(
      (value) => value === true,
      () => false,
    );

  async function remote<T>(run: (signal: AbortSignal) => Promise<T>): Promise<T> {
    if (offline && Date.now() < offline.until) throw new RemoteUnavailableError(offline.message);
    try {
      const result = await run(AbortSignal.timeout(REMOTE_TIMEOUT_MS));
      offline = null;
      return result;
    } catch (error) {
      if (!isUnavailable(error)) throw error;
      const message = error instanceof RemoteRequestError
        ? error.message
        : "The shared workspace could not be reached. Check your connection.";
      offline = { until: Date.now() + REMOTE_RETRY_MS, message };
      throw new RemoteUnavailableError(message);
    }
  }

  async function saveRemote(workbook: Workbook) {
    const body = await gzipJson(workbook);
    await remote((signal) =>
      requestJson(`/api/workbook${scopeQuery}`, {
        method: "PUT",
        headers: { "Content-Type": "application/octet-stream", "X-Body-Encoding": "gzip" },
        body,
        signal,
      }),
    );
  }

  async function migrateLegacyBrowserWorkspace(): Promise<Workbook | null> {
    if (!legacyBrowserStore) return null;
    const legacy = await legacyBrowserStore.load();
    if (!legacy) return null;

    const current = await remote((signal) =>
      requestJson<{ workbook?: unknown }>("/api/workbook?scope=shared", { cache: "no-store", signal }),
    );
    const currentLocal = await browserStore.load();
    let workbook: Workbook;
    if (current.workbook !== null && current.workbook !== undefined) {
      const saved = parseWorkbook(current.workbook);
      if (!saved) throw new Error("MongoDB returned an invalid saved workbook. No local data was changed.");
      if (saved.id !== legacy.id) {
        if (currentLocal) return null;
        await browserStore.save(saved);
        return saved;
      }
      workbook = saved;
    } else {
      if (currentLocal) return null;
      const parsed = parseWorkbook(legacy);
      if (!parsed) throw new Error("The legacy workbook saved in this browser is invalid. No data was uploaded.");
      workbook = parsed;
      await saveRemote(workbook);
    }

    for (const file of await legacyBrowserStore.listFiles()) {
      const migratedFile = { ...file, contentStored: false };
      await remote((signal) =>
        requestJson("/api/csv-files?scope=shared", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ file: migratedFile }),
          signal,
        }),
      );
      await browserStore.addFile(migratedFile);
    }
    await browserStore.save(workbook);
    return workbook;
  }

  function ensureLegacyMigration() {
    if (!legacyMigration) {
      legacyMigration = migrateLegacyBrowserWorkspace().catch((error: unknown) => {
        legacyMigration = null;
        throw error;
      });
    }
    return legacyMigration;
  }

  return {
    async load() {
      const result = await remote((signal) =>
        requestJson<{ workbook?: unknown }>(`/api/workbook${scopeQuery}`, { cache: "no-store", signal }),
      );

      // Changes made here while the database was unreachable are uploaded, not discarded.
      if (await hasPending()) {
        const local = await browserStore.load();
        const workbook = local ? parseWorkbook(local) : null;
        if (workbook) {
          await saveRemote(workbook);
          await setPending(false);
          return workbook;
        }
      }

      const migrated = await ensureLegacyMigration();
      if (migrated) return migrated;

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
    async loadLocal() {
      return await browserStore.loadLocal() ?? await legacyBrowserStore?.loadLocal() ?? null;
    },
    async save(workbook) {
      await browserStore.save(workbook);
      try {
        await saveRemote(workbook);
      } catch (error) {
        if (error instanceof RemoteUnavailableError) await setPending(true);
        throw error;
      }
      await setPending(false);
    },
    async listFiles() {
      await ensureLegacyMigration();
      const result = await remote((signal) =>
        requestJson<{ files?: unknown }>(`/api/csv-files${scopeQuery}`, { cache: "no-store", signal }),
      );
      if (!Array.isArray(result.files)) throw new Error("MongoDB returned an invalid CSV file list.");
      const files = result.files as WorkbookFileRecord[];
      for (const file of files) await browserStore.addFile(file);
      return files;
    },
    async listLocalFiles() {
      const files = await browserStore.listLocalFiles();
      return files.length || !legacyBrowserStore ? files : legacyBrowserStore.listLocalFiles();
    },
    async addFile(file) {
      await browserStore.addFile(file);
      await remote((signal) =>
        requestJson(`/api/csv-files${scopeQuery}`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ file }),
          signal,
        }),
      );
    },
    async removeFile(fileId) {
      // Delete from the shared workspace first, so a failed delete never looks successful.
      await remote((signal) =>
        requestJson(`/api/csv-files?id=${encodeURIComponent(fileId)}${scope === "shared" ? "&scope=shared" : ""}`, { method: "DELETE", signal }),
      );
      await browserStore.removeFile(fileId);
    },
    async loadChat() {
      const result = await remote((signal) =>
        requestJson<{ turns?: unknown }>("/api/ai/history", { cache: "no-store", signal }),
      );
      if (!Array.isArray(result.turns)) throw new Error("MongoDB returned an invalid AI history.");
      if (result.turns.length) {
        const turns = result.turns as ChatTurn[];
        await browserStore.saveChat(turns);
        return turns;
      }

      const legacyTurns = await browserStore.loadChat();
      const turns = legacyTurns.length || !legacyBrowserStore
        ? legacyTurns
        : await legacyBrowserStore.loadChat();
      if (turns.length) {
        await browserStore.saveChat(turns);
        await this.saveChat(turns);
      }
      return turns;
    },
    loadLocalChat: () => browserStore.loadLocalChat(),
    saveLocalChat: (turns) => browserStore.saveLocalChat(turns),
    async saveChat(turns) {
      const latest = turns.slice(-40);
      await browserStore.saveChat(latest);
      await remote((signal) =>
        requestJson("/api/ai/history", {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ turns: latest }),
          signal,
        }),
      );
    },
  };
}

/** Downloads the original contents of an uploaded file from the shared workspace. */
export async function downloadOriginalFile(fileId: string, scope: "personal" | "shared" = "personal"): Promise<Blob> {
  const response = await fetch(`/api/csv-files/content?id=${encodeURIComponent(fileId)}${scope === "shared" ? "&scope=shared" : ""}`, { cache: "no-store" });
  if (!response.ok) {
    const failure = (await response.json().catch(() => ({}))) as { error?: string };
    throw new Error(failure.error ?? "The original file could not be downloaded.");
  }
  if (response.headers.get("x-body-encoding") === "gzip" && response.body) {
    return new Response(response.body.pipeThrough(new DecompressionStream("gzip"))).blob();
  }
  return response.blob();
}

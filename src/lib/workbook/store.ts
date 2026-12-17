import { gzipJson } from "@/lib/gzip-json";
import { parseWorkbook } from "./validate.ts";
import { createWorkbook } from "./model.ts";
import {
  applySharedSheetUpdates,
  canonicalizeSharedSheetNames,
  changedSharedSheetIds,
  conflictingSharedSheetIds,
  mergeSharedFileSheets,
  removeSharedFileSheets,
} from "./workspace-sync.ts";
import type { Workbook, WorkbookFileRecord } from "./types.ts";

type WorkspaceScope = "personal" | "shared";

export type ChatTurn = {
  role: "user" | "assistant";
  content: string;
  changes?: string[];
  status?: "applied" | "preview" | "failed" | "undone" | "none";
};

function persistedFileRecord(file: WorkbookFileRecord): WorkbookFileRecord {
  const record = { ...file };
  delete record.workspaceScope;
  return record;
}

export interface WorkbookStore {
  load(): Promise<Workbook | null>;
  loadLatest(): Promise<Workbook | null>;
  loadLocal(): Promise<Workbook | null>;
  save(workbook: Workbook, overwrite?: boolean): Promise<void>;
  listFiles(): Promise<WorkbookFileRecord[]>;
  listLocalFiles(): Promise<WorkbookFileRecord[]>;
  addFile(file: WorkbookFileRecord): Promise<void>;
  removeFile(fileId: string, scope?: WorkspaceScope): Promise<void>;
  loadChat(): Promise<ChatTurn[]>;
  loadLocalChat(): Promise<ChatTurn[]>;
  saveLocalChat(turns: ChatTurn[]): Promise<void>;
  saveChat(turns: ChatTurn[]): Promise<void>;
  /** The server revision this browser last read or wrote (team stores only). */
  remoteRevision?(): number;
  /**
   * Keeps an edit in this browser at once, marked as not yet in MongoDB, so a
   * reload or a closed tab before the upload finishes uploads it next time.
   */
  saveDraft?(workbook: Workbook): Promise<void>;
  /** Edits from before a reload that a newer team version replaced; returned once. */
  takeRecoveredDraft?(): Workbook | null;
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
    async loadLatest() {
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
    readonly payload: unknown,
  ) {
    super(message);
    this.name = "RemoteRequestError";
  }
}

/** True when the server reports that no database is connected (no MONGODB_URI), as opposed to a passing outage. */
export function isDatabaseNotConfigured(message: string) {
  return /MongoDB is not configured/i.test(message);
}

export class WorkbookConflictError extends Error {
  constructor(
    readonly latestWorkbook: Workbook | null,
    readonly revision: number,
    readonly scope: WorkspaceScope,
    readonly conflictingSheetIds: string[] = [],
  ) {
    super("A newer version of this workbook was saved by someone else.");
    this.name = "WorkbookConflictError";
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
    const failure = (await readJson(response).catch(() => ({}))) as { error?: string };
    throw new RemoteRequestError(failure.error ?? `The request to ${url} failed.`, response.status, failure);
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

export async function uploadOriginalFile(file: File, fileId: string, scope: "personal" | "shared" | "team" = "personal"): Promise<void> {
  const chunkSize = 1024 * 1024;
  const total = Math.ceil(file.size / chunkSize);
  for (let index = 0; index < total; index++) {
    const response = await fetch(`/api/csv-files/content${scope === "shared" ? "?scope=shared" : scope === "team" ? "?scope=team" : ""}`, {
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
export function createTeamStore(
  accountKey: string,
  scope: "personal" | "shared" = "personal",
  options: { teamView?: boolean } = {},
): WorkbookStore {
  // teamView: a member working in the team workspace (never migrates browser data into it).
  const teamView = options.teamView === true;
  const scopedAccountKey = teamView ? `${accountKey}:team` : `${accountKey}:${scope}`;
  const browserStore = createBrowserStore(scopedAccountKey);
  const legacyBrowserStore = scope === "shared" && !teamView ? createBrowserStore(accountKey) : null;
  let offline: { until: number; message: string } | null = null;
  let legacyMigration: Promise<Workbook | null> | null = null;
  const revisions: Record<WorkspaceScope, number> = { personal: 0, shared: 0 };
  let sharedWorkbookForSave: Workbook | null = null;
  let sharedWorkbookViewBase: Workbook | null = null;
  let sharedSheetDisplayNames = new Map<string, string>();
  let sharedFileSheetIds = new Set<string>();
  let sharedFileIds = new Set<string>();
  // Set while this browser holds workbook changes the shared database has not received yet.
  const pendingKey = `pending:${scopedAccountKey}`;
  const sharedQuery = teamView ? "?scope=team" : "?scope=shared";
  const scopeQuery = (workspaceScope: WorkspaceScope) => workspaceScope === "shared" ? sharedQuery : "";
  // The pending marker holds the server revision the unsent edits were made on
  // (true: an older marker without one, from an offline save).
  type PendingMarker = true | { revision: number };
  const setPending = (value: false | PendingMarker) =>
    withStore<unknown>("readwrite", (s) => (value ? s.put(value, pendingKey) : s.delete(pendingKey)) as IDBRequest<unknown>).then(
      () => undefined,
      () => undefined,
    );
  const readPending = () =>
    withStore<unknown>("readonly", (s) => s.get(pendingKey)).then(
      (value): PendingMarker | null =>
        value === true
          ? true
          : value && typeof value === "object" && Number.isSafeInteger((value as { revision?: unknown }).revision)
            ? { revision: (value as { revision: number }).revision }
            : null,
      () => null,
    );
  // Bumped by every draft, so a finished upload only clears the marker if no newer edit came in meanwhile.
  let draftSeq = 0;
  let recoveredDraft: Workbook | null = null;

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

  async function saveRemote(workbook: Workbook, overwrite = false) {
    return saveRemoteTo(workbook, scope, overwrite);
  }

  async function readRemoteWorkspace(target: WorkspaceScope) {
    const result = await remote((signal) =>
      requestJson<{ workbook?: unknown; revision?: unknown }>(`/api/workbook${scopeQuery(target)}`, { cache: "no-store", signal }),
    );
    const revision = typeof result.revision === "number" && Number.isSafeInteger(result.revision)
      ? result.revision
      : 0;
    revisions[target] = revision;
    if (result.workbook === null || result.workbook === undefined) return null;
    const workbook = parseWorkbook(result.workbook);
    if (!workbook) throw new Error("MongoDB returned an invalid saved workbook. No local data was changed.");
    return workbook;
  }

  async function saveRemoteTo(workbook: Workbook, target: WorkspaceScope, overwrite = false) {
    const expectedRevision = revisions[target];
    const body = await gzipJson(workbook);
    try {
      const result = await remote((signal) =>
        requestJson<{ revision?: unknown }>(`/api/workbook${scopeQuery(target)}`, {
          method: "PUT",
          headers: {
            "Content-Type": "application/octet-stream",
            "X-Body-Encoding": "gzip",
            "X-Workbook-Revision": String(expectedRevision),
            "X-Overwrite-Workbook": String(overwrite),
          },
          body,
          signal,
        }),
      );
      revisions[target] = typeof result.revision === "number" && Number.isSafeInteger(result.revision)
        ? result.revision
        : expectedRevision + 1;
    } catch (error) {
      if (!(error instanceof RemoteRequestError) || error.status !== 409) throw error;
      const payload = error.payload as { workbook?: unknown; revision?: unknown } | null;
      let latest = payload?.workbook ? parseWorkbook(payload.workbook) : null;
      let revision = typeof payload?.revision === "number" && Number.isSafeInteger(payload.revision)
        ? payload.revision
        : null;
      if (revision === null) {
        latest = await readRemoteWorkspace(target);
        revision = revisions[target];
      }
      revisions[target] = revision;
      if (latest && JSON.stringify(latest) === JSON.stringify(workbook)) return;
      throw new WorkbookConflictError(latest, revision, target);
    }
  }

  async function readRemoteFiles(target: WorkspaceScope): Promise<WorkbookFileRecord[]> {
    const result = await remote((signal) =>
      requestJson<{ files?: unknown }>(`/api/csv-files${scopeQuery(target)}`, { cache: "no-store", signal }),
    );
    if (!Array.isArray(result.files)) throw new Error("MongoDB returned an invalid CSV file list.");
    return (result.files as WorkbookFileRecord[]).map((file) => ({ ...file, workspaceScope: target }));
  }

  async function loadSharedWorkspace() {
    const [workbook, files] = await Promise.all([
      readRemoteWorkspace("shared"),
      readRemoteFiles("shared"),
    ]);
    sharedWorkbookForSave = workbook;
    sharedWorkbookViewBase = workbook;
    sharedFileIds = new Set(files.map((file) => file.id));
    sharedFileSheetIds = new Set(files.flatMap((file) => file.sheetIds));
    return { workbook, files };
  }

  function createPersonalView(personal: Workbook, shared: Workbook | null) {
    const view = mergeSharedFileSheets(personal, shared, sharedFileSheetIds);
    const sharedNames = new Map(shared?.sheets.map((sheet) => [sheet.id, sheet.name]) ?? []);
    sharedSheetDisplayNames = new Map(
      view.sheets.flatMap((sheet) => {
        const canonicalName = sharedNames.get(sheet.id);
        return canonicalName && canonicalName !== sheet.name ? [[sheet.id, sheet.name] as const] : [];
      }),
    );
    return view;
  }

  async function migrateLegacyBrowserWorkspace(): Promise<Workbook | null> {
    if (!legacyBrowserStore) return null;
    const legacy = await legacyBrowserStore.load();
    if (!legacy) return null;

    const current = await readRemoteWorkspace("shared");
    const currentLocal = await browserStore.load();
    let workbook: Workbook;
    if (current) {
      if (current.id !== legacy.id) {
        if (currentLocal) return null;
        await browserStore.save(current);
        return current;
      }
      workbook = current;
    } else {
      if (currentLocal) return null;
      const parsed = parseWorkbook(legacy);
      if (!parsed) throw new Error("The legacy workbook saved in this browser is invalid. No data was uploaded.");
      workbook = parsed;
      await saveRemoteTo(workbook, "shared");
    }

    for (const file of await legacyBrowserStore.listFiles()) {
      const migratedFile = { ...file, contentStored: false };
      await remote((signal) =>
        requestJson("/api/csv-files?scope=shared", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ file: persistedFileRecord(migratedFile) }),
          signal,
        }),
      );
      await browserStore.addFile(migratedFile);
    }
    await browserStore.save(workbook);
    return workbook;
  }

  async function savePersonalSharedSheets(draft: Workbook, overwrite: boolean) {
    const baseline = sharedWorkbookViewBase;
    if (!baseline || !sharedFileSheetIds.size) return;
    const normalizedDraft = canonicalizeSharedSheetNames(draft, baseline, sharedSheetDisplayNames);
    const changedIds = changedSharedSheetIds(baseline, normalizedDraft, sharedFileSheetIds);
    if (!changedIds.length) return;

    let base = sharedWorkbookForSave ?? baseline;
    let candidate = applySharedSheetUpdates(base, normalizedDraft, changedIds);
    let allowOverwrite = overwrite;
    for (let attempt = 0; attempt < 4; attempt++) {
      try {
        await saveRemoteTo(candidate, "shared", allowOverwrite);
        sharedWorkbookForSave = candidate;
        sharedWorkbookViewBase = applySharedSheetUpdates(baseline, normalizedDraft, changedIds);
        return;
      } catch (error) {
        if (!(error instanceof WorkbookConflictError) || error.scope !== "shared" || !error.latestWorkbook) throw error;
        const conflicts = conflictingSharedSheetIds(baseline, error.latestWorkbook, normalizedDraft, changedIds);
        sharedWorkbookForSave = error.latestWorkbook;
        if (conflicts.length && !allowOverwrite) {
          throw new WorkbookConflictError(error.latestWorkbook, error.revision, "shared", conflicts);
        }
        base = error.latestWorkbook;
        candidate = applySharedSheetUpdates(base, normalizedDraft, changedIds);
        allowOverwrite = false;
      }
    }
    throw new Error("The shared workbook kept changing while saving. Try again.");
  }

  async function decorateWorkspaceFiles(files: WorkbookFileRecord[]) {
    for (const file of files) await browserStore.addFile(file);
    return files;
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

  async function loadLatest(): Promise<Workbook | null> {
    let workbook = await readRemoteWorkspace(scope);
    const sharedWorkspace = scope === "personal" ? await loadSharedWorkspace() : null;
    if (scope === "shared" && !workbook) workbook = await ensureLegacyMigration();
    if (!workbook && scope === "personal") {
      workbook = createWorkbook(crypto.randomUUID(), crypto.randomUUID(), new Date().toISOString());
    }
    if (!workbook) return null;

    const visibleWorkbook = scope === "personal"
      ? createPersonalView(workbook, sharedWorkspace?.workbook ?? null)
      : workbook;
    await browserStore.save(visibleWorkbook);
    await setPending(false);
    return visibleWorkbook;
  }

  return {
    remoteRevision: () => revisions[scope],
    async load() {
      const remoteWorkbook = await readRemoteWorkspace(scope);
      const sharedWorkspace = scope === "personal" ? await loadSharedWorkspace() : null;

      // Changes not yet uploaded (offline, or the page reloaded mid-save) are uploaded, not discarded.
      const pending = await readPending();
      if (pending) {
        const local = await browserStore.load();
        const workbook = local ? parseWorkbook(local) : null;
        if (workbook && pending !== true && pending.revision !== revisions[scope]) {
          // Someone saved a newer version since: show theirs, and keep these edits one Undo away.
          recoveredDraft = workbook;
          await setPending(false);
        } else if (workbook) {
          if (scope === "shared") await saveRemote(workbook);
          else {
            await saveRemoteTo(removeSharedFileSheets(workbook, sharedFileSheetIds), "personal");
            await savePersonalSharedSheets(workbook, false);
          }
          await setPending(false);
          return workbook;
        }
      }

      let workbook = remoteWorkbook;
      if (scope === "shared") {
        const migrated = await ensureLegacyMigration();
        if (migrated) workbook = migrated;
      }

      if (!workbook) {
        const local = await browserStore.load();
        if (local) {
          workbook = parseWorkbook(local);
          if (!workbook) throw new Error("The workbook saved in this browser is invalid. No data was uploaded.");
          await saveRemoteTo(scope === "personal" ? removeSharedFileSheets(workbook, sharedFileSheetIds) : workbook, scope);
        } else if (scope === "personal") {
          workbook = createWorkbook(crypto.randomUUID(), crypto.randomUUID(), new Date().toISOString());
        } else {
          return null;
        }
      }

      const visibleWorkbook = scope === "personal"
        ? createPersonalView(workbook, sharedWorkspace?.workbook ?? null)
        : workbook;
      await browserStore.save(visibleWorkbook);
      return visibleWorkbook;
    },
    loadLatest,
    async loadLocal() {
      return await browserStore.loadLocal() ?? await legacyBrowserStore?.loadLocal() ?? null;
    },
    async saveDraft(workbook) {
      draftSeq++;
      const marker: PendingMarker = { revision: revisions[scope] };
      // One transaction, so the marker never points at an older copy.
      await withStore("readwrite", (s) => {
        s.put(workbook, `workbook:${scopedAccountKey}`);
        return s.put(marker, pendingKey);
      }).catch(() => undefined);
    },
    takeRecoveredDraft() {
      const draft = recoveredDraft;
      recoveredDraft = null;
      return draft;
    },
    async save(workbook, overwrite = false) {
      const seqAtStart = draftSeq;
      await browserStore.save(workbook);
      try {
        if (scope === "shared") {
          await saveRemote(workbook, overwrite);
        } else {
          await saveRemoteTo(removeSharedFileSheets(workbook, sharedFileSheetIds), "personal", overwrite);
          await savePersonalSharedSheets(workbook, overwrite);
        }
      } catch (error) {
        if (error instanceof RemoteUnavailableError) await setPending(true);
        throw error;
      }
      // A newer edit arrived during the upload: it is now based on the revision just saved.
      if (draftSeq === seqAtStart) await setPending(false);
      else await setPending({ revision: revisions[scope] });
    },
    async listFiles() {
      if (scope === "shared") {
        await ensureLegacyMigration();
        return decorateWorkspaceFiles(await readRemoteFiles("shared"));
      }
      const [personalFiles, sharedFiles] = await Promise.all([
        readRemoteFiles("personal"),
        readRemoteFiles("shared"),
      ]);
      sharedFileIds = new Set(sharedFiles.map((file) => file.id));
      sharedFileSheetIds = new Set(sharedFiles.flatMap((file) => file.sheetIds));
      return decorateWorkspaceFiles([...sharedFiles, ...personalFiles]);
    },
    async listLocalFiles() {
      const files = await browserStore.listLocalFiles();
      return files.length || !legacyBrowserStore ? files : legacyBrowserStore.listLocalFiles();
    },
    async addFile(file) {
      const workspaceScope = scope;
      const storedFile = { ...file, workspaceScope };
      await browserStore.addFile(storedFile);
      await remote((signal) =>
        requestJson(`/api/csv-files${scopeQuery(workspaceScope)}`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ file: persistedFileRecord(storedFile) }),
          signal,
        }),
      );
    },
    async removeFile(fileId, requestedScope) {
      const workspaceScope = requestedScope ?? (sharedFileIds.has(fileId) ? "shared" : scope);
      await remote((signal) =>
        requestJson(`/api/csv-files?id=${encodeURIComponent(fileId)}${workspaceScope === "shared" ? "&scope=shared" : ""}`, { method: "DELETE", signal }),
      );
      await browserStore.removeFile(fileId);
      if (workspaceScope === "shared") sharedFileIds.delete(fileId);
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
export async function downloadOriginalFile(fileId: string, scope: "personal" | "shared" | "team" = "personal"): Promise<Blob> {
  const query = scope === "shared" ? "&scope=shared" : scope === "team" ? "&scope=team" : "";
  const response = await fetch(`/api/csv-files/content?id=${encodeURIComponent(fileId)}${query}`, { cache: "no-store" });
  if (!response.ok) {
    const failure = (await response.json().catch(() => ({}))) as { error?: string };
    throw new Error(failure.error ?? "The original file could not be downloaded.");
  }
  if (response.headers.get("x-body-encoding") === "gzip" && response.body) {
    return new Response(response.body.pipeThrough(new DecompressionStream("gzip"))).blob();
  }
  return response.blob();
}

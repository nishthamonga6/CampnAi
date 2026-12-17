"use client";

import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { createSheet, createWorkbook, findSheet } from "@/lib/workbook/model";
import {
  OperationError,
  replayOperations,
  runAndFocus,
  type OperationOutcome,
  type RecordedOperation,
} from "@/lib/workbook/operations";
import { createTeamStore, isDatabaseNotConfigured, RemoteUnavailableError, WorkbookConflictError, type WorkbookStore } from "@/lib/workbook/store";
import type { Sheet, Workbook } from "@/lib/workbook/types";
import { parseWorkbook } from "@/lib/workbook/validate";

const MAX_HISTORY = 60;

export type PendingPreview = {
  proposed: Workbook;
  base: Workbook;
  operations: RecordedOperation[];
};

export type SaveState = "idle" | "saving" | "saved" | "local" | "error";
export type AddSheetsResult = { notes: string[]; workbook: Workbook | null };

type History = { past: Workbook[]; present: Workbook | null; future: Workbook[] };

export function useWorkbook(accountKey: string, scope: "personal" | "shared" = "personal", teamView = false) {
  const store = useMemo<WorkbookStore>(() => createTeamStore(accountKey, scope, { teamView }), [accountKey, scope, teamView]);
  const [history, setHistory] = useState<History>({ past: [], present: null, future: [] });
  const [preview, setPreview] = useState<PendingPreview | null>(null);
  const [saveState, setSaveState] = useState<SaveState>("idle");
  const [loadError, setLoadError] = useState("");
  const [saveError, setSaveError] = useState("");
  const saveTimer = useRef<ReturnType<typeof setTimeout> | null>(null);
  // True once the shared copy has been loaded (or found unreachable); saving waits for it.
  const [ready, setReady] = useState(false);
  // The workbook last read from or written to the shared store, so it is not sent straight back.
  const lastSynced = useRef<Workbook | null>(null);
  const offlineNoticeShown = useRef(false);
  const historyRef = useRef(history);
  useEffect(() => {
    historyRef.current = history;
  }, [history]);

  // Load once: show the browser copy at once, then switch to the shared copy when it arrives.
  useEffect(() => {
    let cancelled = false;
    const blank = () => createWorkbook(crypto.randomUUID(), crypto.randomUUID(), new Date().toISOString());

    // null: no browser copy; "invalid": a copy that failed validation and must be left alone.
    const localRead: Promise<Workbook | "invalid" | null> = store
      .loadLocal()
      .then((local) => (local ? parseWorkbook(local) ?? "invalid" : null))
      .catch(() => null);

    void localRead.then((local) => {
      if (cancelled || !local || local === "invalid") return;
      setHistory((h) => (h.present ? h : { past: [], present: local, future: [] }));
    });

    store
      .load()
      .then((remote) => {
        if (cancelled) return;
        const shared = remote ? parseWorkbook(remote) : null;
        const before = historyRef.current;
        // Edits made while loading are kept when they sit on top of the latest shared version.
        const conflict = !!shared && before.past.length > 0 && before.past[0].updatedAt !== shared.updatedAt;
        lastSynced.current = shared;
        const recovered = store.takeRecoveredDraft?.() ?? null;
        if (recovered && shared) {
          setHistory({ past: [recovered], present: shared, future: [] });
          setLoadError("A teammate saved a newer version while your last changes were still uploading. Showing theirs; press Undo to bring your changes back.");
          setReady(true);
          return;
        }
        setHistory((h) => {
          if (h.past.length === 0) return { past: [], present: shared ?? h.present ?? blank(), future: [] };
          if (!shared || h.past[0].updatedAt === shared.updatedAt) return h;
          return { past: [...h.past, h.present!].slice(-MAX_HISTORY), present: shared, future: [] };
        });
        if (conflict) {
          setLoadError("A newer version of the shared workbook was loaded. Press Undo to bring back the edits you made while it was loading.");
        }
        setReady(true);
      })
      .catch(async (error: unknown) => {
        const local = await localRead;
        if (cancelled) return;
        const remoteError = error instanceof Error ? error.message : "The shared workbook could not be loaded from MongoDB.";
        if (local === "invalid") {
          setHistory((h) => (h.present ? h : { past: [], present: blank(), future: [] }));
          setLoadError(`${remoteError} The browser backup is invalid and was left untouched. A temporary workbook is open and will not be saved.`);
          return;
        }
        // Only edits made from here on are saved; the copy just read is not written back.
        const fallback = local ?? blank();
        lastSynced.current = error instanceof WorkbookConflictError ? null : fallback;
        setHistory((h) => (h.present ? h : { past: [], present: fallback, future: [] }));
        offlineNoticeShown.current = true;
        setSaveState("local");
        setLoadError(
          isDatabaseNotConfigured(remoteError)
            ? "Working offline: the database isn't connected on this server. Your sheets are saved in this browser and will sync once it's connected."
            : `${remoteError} Showing the copy saved in this browser. Changes are kept here and will reach the team once the shared workspace is reachable.`,
        );
        setReady(true);
      });
    return () => {
      cancelled = true;
    };
  }, [store]);

  // Save after changes settle. The browser keeps each edit at once, so a reload before the upload loses nothing.
  const present = history.present;
  const [uploading, setUploading] = useState(false);
  useEffect(() => {
    if (!present || !ready || present === lastSynced.current) return;
    void store.saveDraft?.(present);
    setUploading(true);
    if (saveTimer.current) clearTimeout(saveTimer.current);
    saveTimer.current = setTimeout(() => {
      saveTimer.current = null;
      setSaveState("saving");
      store
        .save(present)
        .finally(() => {
          if (historyRef.current.present === present) setUploading(false);
        })
        .then(() => {
          lastSynced.current = present;
          offlineNoticeShown.current = false;
          setSaveState("saved");
          setSaveError("");
        })
        .catch(async (error: unknown) => {
          if (error instanceof WorkbookConflictError) {
            const conflictingSheets = error.conflictingSheetIds
              .map((id) => present.sheets.find((sheet) => sheet.id === id)?.name)
              .filter((name): name is string => !!name);
            const target = "This workspace";
            const detail = conflictingSheets.length ? ` (${conflictingSheets.join(", ")})` : "";
            const overwrite = window.confirm(
              `${target} changed while you were editing${detail}. Replace the newer version with your changes? Choose Cancel to reload the latest version without applying the conflicting edits.`,
            );
            if (overwrite) {
              try {
                await store.save(present, true);
                lastSynced.current = present;
                offlineNoticeShown.current = false;
                setSaveState("saved");
                setSaveError("");
              } catch (retryError) {
                setSaveState("error");
                setSaveError(
                  retryError instanceof WorkbookConflictError
                    ? "Another update arrived during the overwrite. Your changes were not applied; make another edit to review the conflict again."
                    : retryError instanceof Error
                      ? retryError.message
                      : "The workbook could not be saved.",
                );
              }
            } else {
              try {
                const latest = await store.loadLatest();
                if (latest) {
                  lastSynced.current = latest;
                  historyRef.current = { past: [], present: latest, future: [] };
                  setHistory(historyRef.current);
                  setSaveState("saved");
                  setSaveError("Loaded the latest version. Conflicting edits were not applied.");
                }
              } catch (reloadError) {
                setSaveState("error");
                setSaveError(reloadError instanceof Error ? reloadError.message : "The latest workbook could not be loaded.");
              }
            }
            return;
          }
          if (error instanceof RemoteUnavailableError) {
            // Saved in this browser; the shared database is unreachable for now.
            setSaveState("local");
            if (!offlineNoticeShown.current) {
              offlineNoticeShown.current = true;
              setSaveError(
                isDatabaseNotConfigured(error.message)
                  ? "Working offline: the database isn't connected on this server. Your changes are saved in this browser."
                  : `${error.message} Your changes are saved in this browser.`,
              );
            }
            return;
          }
          setSaveState("error");
          setSaveError(error instanceof Error ? error.message : "The shared workbook could not be saved.");
        });
    }, 400);
    return () => {
      if (saveTimer.current) clearTimeout(saveTimer.current);
      saveTimer.current = null;
    };
  }, [present, ready, store]);

  // Ask before leaving while an edit is still on its way to MongoDB.
  useEffect(() => {
    if (!uploading) return;
    const warn = (event: BeforeUnloadEvent) => event.preventDefault();
    window.addEventListener("beforeunload", warn);
    return () => window.removeEventListener("beforeunload", warn);
  }, [uploading]);

  const commit = useCallback((next: Workbook, recordHistory = true) => {
    setHistory((h) => {
      if (!h.present) return h;
      if (!recordHistory) return { ...h, present: next };
      return { past: [...h.past, h.present].slice(-MAX_HISTORY), present: next, future: [] };
    });
  }, []);

  /** Runs one engine operation locally (toolbar, cell edits). Throws OperationError on failure. */
  const apply = useCallback(
    (tool: string, input: Record<string, unknown>): OperationOutcome => {
      if (!history.present) throw new OperationError("The workbook is still loading.");
      if (preview) throw new OperationError("Apply or discard the AI preview first.");
      const outcome = runAndFocus(history.present, tool, input, {
        newId: () => crypto.randomUUID(),
        now: new Date().toISOString(),
      });
      if (outcome.mutated) commit(outcome.workbook);
      return outcome;
    },
    [commit, history.present, preview],
  );

  const undo = useCallback(
    (steps = 1) => {
      const count = Math.min(steps, history.past.length);
      if (!count) return 0;
      setHistory((h) => {
        let { past, present: current, future } = h;
        for (let i = 0; i < count && past.length && current; i++) {
          future = [current, ...future];
          current = past[past.length - 1];
          past = past.slice(0, -1);
        }
        return { past, present: current, future };
      });
      return count;
    },
    [history.past.length],
  );

  const redo = useCallback(() => {
    setHistory((h) => {
      if (!h.future.length || !h.present) return h;
      return { past: [...h.past, h.present], present: h.future[0], future: h.future.slice(1) };
    });
  }, []);

  /**
   * Replays operations the server confirmed and keeps them straight away;
   * the chat offers an Undo button for them. Returns the new workbook.
   */
  const applyConfirmed = useCallback(
    (operations: RecordedOperation[], now: string): Workbook | null => {
      const base = history.present;
      if (!base) throw new OperationError("The workbook is still loading.");
      const changing = operations.filter((op) => !op.clientAction);
      if (!changing.length) return null;
      const proposed = replayOperations(base, changing, now);
      commit(proposed);
      return proposed;
    },
    [commit, history.present],
  );

  const confirmPreview = useCallback(() => {
    if (!preview) return;
    setHistory((h) => (h.present ? { past: [...h.past, preview.base].slice(-MAX_HISTORY), present: preview.proposed, future: [] } : h));
    setPreview(null);
  }, [preview]);

  const discardPreview = useCallback(() => setPreview(null), []);

  const setActiveSheet = useCallback(
    (sheetId: string) => {
      if (!history.present || history.present.activeSheetId === sheetId) return;
      commit({ ...history.present, activeSheetId: sheetId }, false);
    },
    [commit, history.present],
  );

  /** Adds imported sheets, applying the default template when one is set. */
  const addSheets = useCallback(
    (sheets: Sheet[]): AddSheetsResult => {
      const current = history.present;
      if (!current) return { notes: [], workbook: null };
      const notes: string[] = [];
      const taken = new Set(current.sheets.map((s) => s.name.toLowerCase()));
      let next: Workbook = current;
      // Replace the starter sheet if it is still empty.
      const starter = current.sheets.length === 1 && Object.keys(current.sheets[0].cells).length === 0 ? current.sheets[0] : null;
      if (starter) {
        next = { ...next, sheets: [] };
        taken.clear();
      }
      for (const sheet of sheets) {
        let name = sheet.name.slice(0, 60) || "Sheet";
        for (let i = 2; taken.has(name.toLowerCase()); i++) name = `${sheet.name.slice(0, 55)} (${i})`;
        taken.add(name.toLowerCase());
        next = { ...next, sheets: [...next.sheets, { ...sheet, name }], activeSheetId: sheet.id };
        const template = next.templates.find((t) => t.id === next.defaultTemplateId);
        if (template) {
          try {
            next = runAndFocus(next, "apply_template", { target_sheet: sheet.id, template: template.id }, { newId: () => crypto.randomUUID(), now: new Date().toISOString() }).workbook;
            notes.push(`Applied the default template "${template.name}" to "${name}".`);
          } catch (error) {
            notes.push(`Could not apply the default template to "${name}": ${error instanceof Error ? error.message : "unknown error"}`);
          }
        }
      }
      commit(next);
      return { notes, workbook: next };
    },
    [commit, history.present],
  );

  /** Removes sheets (for example those of a deleted file). An empty sheet is left if none remain. */
  const removeSheets = useCallback(
    (sheetIds: string[]): Workbook | null => {
      const current = history.present;
      if (!current) return null;
      const doomed = new Set(sheetIds);
      let sheets = current.sheets.filter((sheet) => !doomed.has(sheet.id));
      if (sheets.length === current.sheets.length) return current;
      if (!sheets.length) sheets = [createSheet(crypto.randomUUID(), "Sheet1")];
      const activeSheetId = sheets.some((sheet) => sheet.id === current.activeSheetId) ? current.activeSheetId : sheets[0].id;
      const next: Workbook = { ...current, sheets, activeSheetId, updatedAt: new Date().toISOString() };
      commit(next);
      return next;
    },
    [commit, history.present],
  );

  /**
   * Picks up changes teammates saved since this page loaded. Only runs when
   * nothing here is unsaved or waiting for confirmation, so no edit is lost.
   * Resolves true if the workbook was replaced with the newer copy.
   */
  const refreshFromServer = useCallback(async (): Promise<boolean> => {
    const current = historyRef.current.present;
    const idle = () =>
      !preview && !saveTimer.current && historyRef.current.present === lastSynced.current && ready;
    if (!current || !idle()) return false;
    const latest = await store.loadLatest();
    // Something changed here while loading: keep the local edits and let them save.
    if (!latest || !idle() || historyRef.current.present !== current) return false;
    // Stay on the sheet being viewed, and don't save that choice back (it would ping-pong between viewers).
    const keepSheet = latest.sheets.some((sheet) => sheet.id === current.activeSheetId);
    const next = keepSheet ? { ...latest, activeSheetId: current.activeSheetId } : latest;
    lastSynced.current = next;
    historyRef.current = { past: [], present: next, future: [] };
    setHistory(historyRef.current);
    return true;
  }, [preview, ready, store]);

  const workbook = preview ? preview.proposed : history.present;
  const activeSheet = workbook ? findSheet(workbook, workbook.activeSheetId) : null;

  return {
    workbook,
    committed: history.present,
    activeSheet,
    preview,
    saveState,
    loadError,
    saveError,
    clearSaveError: () => setSaveError(""),
    clearLoadError: () => setLoadError(""),
    canUndo: history.past.length > 0 && !preview,
    canRedo: history.future.length > 0 && !preview,
    store,
    refreshFromServer,
    apply,
    undo,
    redo,
    applyConfirmed,
    confirmPreview,
    discardPreview,
    setActiveSheet,
    addSheets,
    removeSheets,
  };
}

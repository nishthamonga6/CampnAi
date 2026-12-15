"use client";

import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { createWorkbook, findSheet } from "@/lib/workbook/model";
import {
  OperationError,
  replayOperations,
  runAndFocus,
  type OperationOutcome,
  type RecordedOperation,
} from "@/lib/workbook/operations";
import { createTeamStore, type WorkbookStore } from "@/lib/workbook/store";
import type { Sheet, Workbook } from "@/lib/workbook/types";
import { parseWorkbook } from "@/lib/workbook/validate";

const MAX_HISTORY = 60;

export type PendingPreview = {
  proposed: Workbook;
  base: Workbook;
  operations: RecordedOperation[];
};

export type SaveState = "idle" | "saving" | "saved" | "error";
export type AddSheetsResult = { notes: string[]; workbook: Workbook | null };

type History = { past: Workbook[]; present: Workbook | null; future: Workbook[] };

export function useWorkbook(accountKey: string) {
  const store = useMemo<WorkbookStore>(() => createTeamStore(accountKey), [accountKey]);
  const [history, setHistory] = useState<History>({ past: [], present: null, future: [] });
  const [preview, setPreview] = useState<PendingPreview | null>(null);
  const [saveState, setSaveState] = useState<SaveState>("idle");
  const [loadError, setLoadError] = useState("");
  const [saveError, setSaveError] = useState("");
  const saveTimer = useRef<ReturnType<typeof setTimeout> | null>(null);
  const loaded = useRef(false);

  // Load once.
  useEffect(() => {
    let cancelled = false;
    store
      .load()
      .then((stored) => {
        if (cancelled) return;
        const workbook = (stored && parseWorkbook(stored)) || createWorkbook(crypto.randomUUID(), crypto.randomUUID(), new Date().toISOString());
        loaded.current = true;
        setHistory({ past: [], present: workbook, future: [] });
      })
      .catch(async (error: unknown) => {
        if (cancelled) return;
        const remoteError = error instanceof Error
          ? error.message
          : "The shared workbook could not be loaded from MongoDB.";
        let local: Workbook | null = null;
        let localError = "";
        try {
          local = await store.loadLocal();
        } catch (backupError) {
          localError = backupError instanceof Error ? backupError.message : "The browser backup could not be loaded.";
        }
        if (cancelled) return;

        const fallback = local ? parseWorkbook(local) : null;
        if (local && !fallback) {
          const temporary = createWorkbook(crypto.randomUUID(), crypto.randomUUID(), new Date().toISOString());
          setHistory({ past: [], present: temporary, future: [] });
          setLoadError(`${remoteError} The browser backup is invalid and was left untouched. A temporary workbook is open.`);
          return;
        }

        const workbook = fallback ?? createWorkbook(crypto.randomUUID(), crypto.randomUUID(), new Date().toISOString());
        loaded.current = true;
        setHistory({ past: [], present: workbook, future: [] });
        setLoadError(
          `${remoteError} ${localError ? `${localError} ` : ""}Showing browser data only; changes will not sync to other devices until MongoDB is configured.`,
        );
      });
    return () => {
      cancelled = true;
    };
  }, [store]);

  // Save after changes settle.
  const present = history.present;
  useEffect(() => {
    if (!present || !loaded.current) return;
    if (saveTimer.current) clearTimeout(saveTimer.current);
    saveTimer.current = setTimeout(() => {
      setSaveState("saving");
      store
        .save(present)
        .then(() => {
          setSaveState("saved");
          setSaveError("");
        })
        .catch((error: unknown) => {
          setSaveState("error");
          setSaveError(error instanceof Error ? error.message : "The shared workbook could not be saved.");
        });
    }, 400);
    return () => {
      if (saveTimer.current) clearTimeout(saveTimer.current);
    };
  }, [present, store]);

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
   * Replays operations the server confirmed. Structural changes become a
   * preview; others are kept immediately (and can be undone).
   */
  const applyConfirmed = useCallback(
    (operations: RecordedOperation[], now: string): { previewing: boolean } => {
      const base = history.present;
      if (!base) throw new OperationError("The workbook is still loading.");
      const changing = operations.filter((op) => !op.clientAction);
      if (!changing.length) return { previewing: false };
      const proposed = replayOperations(base, changing, now);
      if (changing.some((op) => op.structural)) {
        setPreview({ proposed, base, operations: changing });
        return { previewing: true };
      }
      commit(proposed);
      return { previewing: false };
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
    apply,
    undo,
    redo,
    applyConfirmed,
    confirmPreview,
    discardPreview,
    setActiveSheet,
    addSheets,
  };
}

"use client";

import Link from "next/link";
import { useRouter } from "next/navigation";
import { useCallback, useDeferredValue, useEffect, useMemo, useRef, useState, type ChangeEvent, type CSSProperties, type DragEvent } from "react";
import { parseA1, rangeToA1 } from "@/lib/workbook/address";
import { buildSheetView } from "@/lib/workbook/display";
import { detectHeaderRow, findSheet, usedRange } from "@/lib/workbook/model";
import { findImportDuplicates, hashFileContent, type PendingImport } from "@/lib/workbook/import-duplicates";
import { downloadOriginalFile, uploadOriginalFile } from "@/lib/workbook/store";
import type { Workbook, WorkbookFileRecord } from "@/lib/workbook/types";
import { AssistantPanel } from "./assistant-panel";
import { cellCss, selectionRange, type GridSelection } from "./sheet-grid";
import { useWorkbook } from "./use-workbook";
import { WorkbookPanel } from "./workbook-panel";
import { downloadCsv, downloadXlsx, readSpreadsheetFile } from "./workbook-io";
import { fullTime, personName, relativeTime } from "./people";
import { ChangeHistory } from "./change-history";

type AIProvider = "openai" | "anthropic" | "gemini" | null;
type PreviewRow = { key: number; values: string[]; styles: CSSProperties[] };

const START: GridSelection = { anchor: { row: 0, col: 0 }, focus: { row: 0, col: 0 } };
const PREVIEW_LIMIT = 500;

export default function DashboardClient({
  email,
  aiProvider,
  isTeamAccount,
  teamEmail,
}: {
  email: string;
  aiProvider: AIProvider;
  isTeamAccount: boolean;
  /** The shared team login, shown as "Team account". */
  teamEmail: string;
}) {
  // Everyone edits the team sheets (each change is credited to its author).
  // Members also have private drafts, which they put on the team sheets with Go live.
  const workspaceMode = "shared" as const;
  // `opened` changes on every switch, so reopening the same view reloads it (e.g. after Go live).
  const [target, setTarget] = useState<{ view: "team" | "drafts"; fileId?: string; opened: number }>({ view: "team", opened: 0 });
  const teamView = !isTeamAccount && target.view === "team";
  return (
    <DashboardWorkspace
      key={`${email.toLowerCase()}:${workspaceMode}:${teamView ? "team" : "mine"}:${target.opened}`}
      email={email}
      aiProvider={aiProvider}
      workspaceMode={workspaceMode}
      isTeamAccount={isTeamAccount}
      teamView={teamView}
      teamEmail={teamEmail}
      openFileId={target.fileId}
      onOpen={isTeamAccount ? undefined : (view, fileId) => setTarget((current) => ({ view, fileId, opened: current.opened + 1 }))}
    />
  );
}

function DashboardWorkspace({
  email,
  aiProvider,
  workspaceMode,
  isTeamAccount,
  teamView,
  teamEmail,
  openFileId,
  onOpen,
}: {
  email: string;
  aiProvider: AIProvider;
  workspaceMode: "shared" | "personal";
  isTeamAccount: boolean;
  /** A member working in the team sheets (rather than their own drafts). */
  teamView: boolean;
  teamEmail: string;
  /** A file to open once this view has loaded. */
  openFileId?: string;
  /** Members only: switch between the team sheets and their drafts. */
  onOpen?: (view: "team" | "drafts", fileId?: string) => void;
}) {
  const router = useRouter();
  const fileInput = useRef<HTMLInputElement>(null);
  const book = useWorkbook(email.toLowerCase(), workspaceMode, teamView);
  const [selectionState, setSelectionState] = useState<{ sheetId: string | undefined; value: GridSelection }>({
    sheetId: undefined,
    value: START,
  });
  const [files, setFiles] = useState<WorkbookFileRecord[]>([]);
  const [filesExpanded, setFilesExpanded] = useState(false);
  const [search, setSearch] = useState("");
  const [notice, setNotice] = useState("");
  const [fileError, setFileError] = useState("");
  const [isLoading, setIsLoading] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const [googleLink, setGoogleLink] = useState("");
  const [isFetchingLink, setIsFetchingLink] = useState(false);
  const [isSigningOut, setIsSigningOut] = useState(false);
  const [deletingFileId, setDeletingFileId] = useState<string | null>(null);
  const [publishingFileId, setPublishingFileId] = useState<string | null>(null);
  const [otherFiles, setOtherFiles] = useState<WorkbookFileRecord[]>([]);
  const [historyOpen, setHistoryOpen] = useState(false);
  const [sheetEdits, setSheetEdits] = useState<Record<string, { by: string; at: string; team?: boolean }>>({});
  const [otherFilesTick, setOtherFilesTick] = useState(0);
  const openedFileRef = useRef(false);
  // Only used on narrow screens, where the AI dock slides in instead of always showing.
  const [aiDockOpen, setAiDockOpen] = useState(false);
  const [aiBusy, setAiBusy] = useState(false);
  const deferredSearch = useDeferredValue(search);

  const workbook = book.workbook;
  const sheet = book.activeSheet;
  const sheetId = sheet?.id;
  const selection = selectionState.sheetId === sheetId ? selectionState.value : START;
  const setSelection = useCallback(
    (value: GridSelection) => setSelectionState({ sheetId, value }),
    [sheetId],
  );
  const shownNotice = notice || book.loadError || book.saveError || fileError;

  useEffect(() => {
    let cancelled = false;
    book.store
      .listFiles()
      .then((storedFiles) => {
        if (!cancelled) {
          setFiles(storedFiles);
          setFileError("");
        }
      })
      .catch(async (error: unknown) => {
        if (!cancelled) {
          const remoteError = error instanceof Error ? error.message : "The shared CSV file list could not be loaded.";
          try {
            const localFiles = await book.store.listLocalFiles();
            if (cancelled) return;
            setFiles(localFiles);
            setFileError(`${remoteError} Showing browser file records only.`);
          } catch (localError) {
            setFileError(
              `${remoteError} ${
                localError instanceof Error ? localError.message : "The browser file backup could not be loaded."
              }`,
            );
          }
        }
      });
    return () => {
      cancelled = true;
    };
  }, [book.store]);

  // Members see both lists: load the one this view's workbook doesn't cover.
  useEffect(() => {
    if (isTeamAccount) return;
    let cancelled = false;
    fetch(`/api/csv-files?scope=${teamView ? "shared" : "team"}`, { cache: "no-store" })
      .then((response) => (response.ok ? response.json() : { files: [] }))
      .then((result: { files?: WorkbookFileRecord[] }) => {
        if (!cancelled) setOtherFiles(Array.isArray(result.files) ? result.files : []);
      })
      .catch(() => undefined);
    return () => {
      cancelled = true;
    };
  }, [isTeamAccount, teamView, otherFilesTick]);

  // Who last changed each sheet, and whether a teammate saved something newer:
  // checked with the workbook, after every save, every 20 seconds while the tab
  // is visible, and when you come back to the tab.
  const [editsTick, setEditsTick] = useState(0);
  useEffect(() => {
    const refresh = () => {
      if (document.visibilityState === "visible") setEditsTick((tick) => tick + 1);
    };
    const timer = window.setInterval(refresh, 20_000);
    window.addEventListener("focus", refresh);
    document.addEventListener("visibilitychange", refresh);
    return () => {
      window.clearInterval(timer);
      window.removeEventListener("focus", refresh);
      document.removeEventListener("visibilitychange", refresh);
    };
  }, []);
  const { store: workbookStore, refreshFromServer } = book;
  useEffect(() => {
    if (book.saveState === "saving") return;
    let cancelled = false;
    fetch(`/api/workbook/edits?scope=${teamView ? "team" : "shared"}`, { cache: "no-store" })
      .then((response) => (response.ok ? response.json() : null))
      .then(async (result: { edits?: Record<string, { by: string; at: string; team?: boolean }>; revision?: number } | null) => {
        if (cancelled || !result?.edits) return;
        setSheetEdits(result.edits);
        const known = workbookStore.remoteRevision?.();
        if (typeof result.revision !== "number" || known === undefined || result.revision <= known) return;
        // A teammate saved a newer version: bring it in (only if nothing here is unsaved).
        if (!(await refreshFromServer()) || cancelled) return;
        const latestFiles = await workbookStore.listFiles().catch(() => null);
        if (cancelled) return;
        if (latestFiles) setFiles(latestFiles);
        setOtherFilesTick((tick) => tick + 1);
        const newest = Object.values(result.edits)
          .filter((edit) => edit.by.toLowerCase() !== email.toLowerCase())
          .sort((a, b) => b.at.localeCompare(a.at))[0];
        setNotice(
          newest
            ? `Showing the latest changes from ${personName(newest.by, { team: newest.team })}.`
            : "Showing the latest team changes.",
        );
      })
      .catch(() => undefined);
    return () => {
      cancelled = true;
    };
  }, [teamView, book.saveState, editsTick, workbookStore, refreshFromServer, email]);

  const activeEdit = sheetId ? sheetEdits[sheetId] : undefined;
  const lastEdit = activeEdit
    ? {
        name: activeEdit.by.toLowerCase() === email.toLowerCase() ? "you" : personName(activeEdit.by, { team: activeEdit.team }),
        initial: personName(activeEdit.by, { team: activeEdit.team }).charAt(0),
        when: relativeTime(activeEdit.at),
        full: fullTime(activeEdit.at),
      }
    : undefined;

  // Open the file picked in the other list once this view has loaded.
  useEffect(() => {
    if (!openFileId || openedFileRef.current || !workbook) return;
    const file = files.find((item) => item.id === openFileId);
    if (!file) return;
    openedFileRef.current = true;
    const target = file.sheetIds.find((id) => workbook.sheets.some((item) => item.id === id));
    if (target) book.setActiveSheet(target);
  }, [openFileId, files, workbook, book]);

  async function registerImportedFile(
    file: File,
    sheets: Awaited<ReturnType<typeof readSpreadsheetFile>>,
    updatedWorkbook: NonNullable<typeof workbook>,
    notes: string[],
    contentHash: string,
  ) {
    const record: WorkbookFileRecord = {
      id: crypto.randomUUID(),
      name: file.name,
      kind: file.name.toLowerCase().endsWith(".xlsm")
        ? "xlsm"
        : file.name.toLowerCase().endsWith(".xlsx")
          ? "xlsx"
          : "csv",
      sizeBytes: file.size,
      sheetIds: sheets.map((importedSheet) => importedSheet.id),
      uploadedAt: new Date().toISOString(),
      contentHash,
    };
    let workbookSyncError = "";
    try {
      await book.store.save(updatedWorkbook);
    } catch (error) {
      workbookSyncError = error instanceof Error ? error.message : "MongoDB could not save the workbook.";
    }

    if (workbookSyncError) {
      let fileSyncError = "";
      try {
        await book.store.addFile(record);
      } catch (error) {
        fileSyncError = error instanceof Error ? error.message : "MongoDB could not save the file listing.";
      }
      try {
        setFiles(await book.store.listLocalFiles());
      } catch (error) {
        setFileError(error instanceof Error ? error.message : "The local file list could not be loaded.");
      }
      setNotice(
        `Imported ${file.name} into this browser only. ${workbookSyncError}${
          fileSyncError && fileSyncError !== workbookSyncError ? ` The file listing has not been synced: ${fileSyncError}` : ""
        }`,
      );
      return;
    }

    try {
      await book.store.addFile(record);
    } catch (error) {
      try {
        setFiles(await book.store.listLocalFiles());
      } catch (localError) {
        setFileError(localError instanceof Error ? localError.message : "The local file list could not be loaded.");
      }
      setNotice(
        `The sheet data was saved, but ${file.name} could not be added to All CSV Files: ${
          error instanceof Error ? error.message : "MongoDB could not save the file record."
        }`,
      );
      return;
    }
    setFiles((current) => [record, ...current.filter((item) => item.id !== record.id)].slice(0, 200));
    setFileError("");
    try {
      await uploadOriginalFile(file, record.id, teamView ? "team" : workspaceMode);
      setFiles((current) => current.map((item) => item.id === record.id ? { ...item, contentStored: true } : item));
      setNotice(
        `Saved ${file.name}, its original file contents, and its sheet data to the ${isTeamAccount ? "team" : "your"} workspace.${notes.length ? ` ${notes.join(" ")}` : ""}`,
      );
    } catch (error) {
      setNotice(
        `The sheet data and file listing were saved, but the original contents of ${file.name} could not be fully saved: ${
          error instanceof Error ? error.message : "MongoDB did not confirm the upload."
        }`,
      );
    }
  }

  async function importFiles(list: File[]) {
    if (!list.length) return;
    if (book.preview || aiBusy) {
      setNotice("Finish the current AI change first.");
      return;
    }
    setNotice("");
    setIsLoading(true);
    try {
      // Read every file first, then add all of their sheets in one step so no tab is lost.
      const read: Array<PendingImport & { file: File }> = [];
      const failed: string[] = [];
      for (const file of list.slice(0, 20)) {
        try {
          read.push({
            file,
            fileName: file.name,
            contentHash: await hashFileContent(file),
            sheets: await readSpreadsheetFile(file),
          });
        } catch (error) {
          failed.push(`${file.name}: ${error instanceof Error ? error.message : "could not be read."}`);
        }
      }
      if (!read.length) throw new Error(failed.join(" "));
      if (!workbook) throw new Error("The workbook is still loading.");
      const duplicateIssues = findImportDuplicates(workbook, read, files);
      if (duplicateIssues.length && !window.confirm(
        `Potential duplicates were found:\n\n${duplicateIssues.map((issue) => `• ${issue}`).join("\n")}\n\nAdd them anyway? Duplicate data will be kept.`,
      )) {
        setNotice("Import cancelled. No sheets were added.");
        return;
      }
      const result = book.addSheets(read.flatMap((entry) => entry.sheets));
      if (!result.workbook) throw new Error("The workbook is still loading.");
      for (const entry of read) await registerImportedFile(entry.file, entry.sheets, result.workbook, result.notes, entry.contentHash);
      const tabCount = read.reduce((total, entry) => total + entry.sheets.length, 0);
      if (read.length > 1 || tabCount > 1 || failed.length) {
        setNotice(
          `Imported ${tabCount} sheet${tabCount === 1 ? "" : "s"} from ${read.length} file${read.length === 1 ? "" : "s"}: ${read
            .flatMap((entry) => entry.sheets.map((s) => s.name))
            .slice(0, 12)
            .join(", ")}${tabCount > 12 ? "…" : ""}. Pick a tab below the grid; the AI can work on any of them.${failed.length ? ` Not imported: ${failed.join(" ")}` : ""}`,
        );
      }
    } catch (error) {
      setNotice(error instanceof Error ? error.message : "Could not read or save this file.");
    } finally {
      setIsLoading(false);
    }
  }

  async function importGoogleSheet() {
    const url = googleLink.trim();
    if (!url) return;
    if (book.preview || aiBusy) {
      setNotice("Finish the current AI change first.");
      return;
    }
    setNotice("");
    setIsFetchingLink(true);
    try {
      const response = await fetch("/api/import/google-sheet", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ url }),
      });
      if (!response.ok) {
        const body = (await response.json().catch(() => null)) as { error?: string } | null;
        throw new Error(body?.error ?? `Could not import this Google Sheet (HTTP ${response.status}).`);
      }
      const name = decodeURIComponent(response.headers.get("x-file-name") ?? "Google%20Sheet.xlsx");
      const file = new File([await response.blob()], name, {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      });
      setGoogleLink("");
      await importFiles([file]);
    } catch (error) {
      setNotice(error instanceof Error ? error.message : "Could not import this Google Sheet.");
    } finally {
      setIsFetchingLink(false);
    }
  }

  function handleFileChange(event: ChangeEvent<HTMLInputElement>) {
    void importFiles(Array.from(event.currentTarget.files ?? []));
    event.currentTarget.value = "";
  }

  function handleDrop(event: DragEvent<HTMLDivElement>) {
    event.preventDefault();
    setIsDragging(false);
    if (book.preview || aiBusy) {
      setNotice("Finish the current AI change first.");
      return;
    }
    void importFiles(Array.from(event.dataTransfer.files));
  }

  async function deleteFile(file: WorkbookFileRecord) {
    if (book.preview || aiBusy) {
      setNotice("Finish the current AI change before deleting files.");
      return;
    }
    const sheetIds = file.sheetIds.filter((id) => workbook?.sheets.some((item) => item.id === id));
    const sheetNote = sheetIds.length ? ` Its ${sheetIds.length === 1 ? "sheet" : `${sheetIds.length} sheets`} will be removed from the workbook too.` : "";
    const impact = file.workspaceScope === "shared" || workspaceMode === "shared"
      ? " This cannot be undone for teammates."
      : " This only affects your personal workspace.";
    if (!window.confirm(`Delete ${file.name}?${sheetNote}${impact}`)) return;
    setDeletingFileId(file.id);
    try {
      // Remove the shared record first; the sheets go only if that worked.
      await book.store.removeFile(file.id, file.workspaceScope ?? workspaceMode);
      setFiles((current) => current.filter((item) => item.id !== file.id));
      if (sheetIds.length) book.removeSheets(sheetIds);
      setFileError("");
      setNotice(`Deleted ${file.name}.`);
    } catch (error) {
      setNotice(
        `Could not delete ${file.name}: ${error instanceof Error ? error.message : "the workspace did not respond."}`,
      );
    } finally {
      setDeletingFileId(null);
    }
  }

  function selectFile(file: WorkbookFileRecord) {
    if (book.preview || aiBusy) {
      setNotice("Finish the current AI change before switching files.");
      return;
    }
    const target = file.sheetIds.find((id) => workbook?.sheets.some((item) => item.id === id));
    if (!target) {
      void restoreFile(file);
      return;
    }
    book.setActiveSheet(target);
    setNotice("");
  }

  /** Puts one of this member's drafts on the team sheets; going live again updates the team copy. */
  async function publishFile(file: WorkbookFileRecord) {
    if (!teamView && (book.saveState === "saving" || book.saveState === "local" || book.saveState === "error")) {
      setNotice("Wait until your latest changes are saved, then press Go live again.");
      return;
    }
    if (!window.confirm(
      file.liveAt
        ? `Update ${file.name} on the team sheets with your latest changes?\n\nThe team will see it as updated by you.`
        : `Put ${file.name} live on the team sheets?\n\nEveryone with a @campnai.com account will see it, marked as added by you. Later edits stay in your drafts until you press Go live again.`,
    )) return;
    setPublishingFileId(file.id);
    try {
      const response = await fetch("/api/publish", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ fileId: file.id }),
      });
      const result = (await response.json().catch(() => ({}))) as {
        error?: string;
        liveAt?: string;
        updated?: boolean;
        file?: { id?: string };
      };
      if (!response.ok) throw new Error(result.error ?? "Could not put the file live.");
      if (teamView) {
        // Reload the team sheets so the new or updated file shows, and open it.
        onOpen?.("team", result.file?.id);
        return;
      }
      const liveAt = result.liveAt ?? new Date().toISOString();
      setFiles((current) => current.map((item) => (item.id === file.id ? { ...item, liveAt } : item)));
      setOtherFilesTick((tick) => tick + 1);
      setNotice(
        result.updated
          ? `${file.name} is updated on the team sheets.`
          : `${file.name} is live on the team sheets. Press Go live again after changes to update it.`,
      );
    } catch (error) {
      setNotice(error instanceof Error ? error.message : "Could not put the file live.");
    } finally {
      setPublishingFileId(null);
    }
  }

  /** Rebuilds the sheets of a listed file from its saved original when they are missing from the workbook. */
  async function restoreFile(file: WorkbookFileRecord) {
    if (!workbook) {
      setNotice("The workbook is still loading.");
      return;
    }
    setIsLoading(true);
    setNotice(`Restoring ${file.name} from your saved files…`);
    try {
      const fileScope = teamView ? "team" : file.workspaceScope ?? workspaceMode;
      const blob = await downloadOriginalFile(file.id, fileScope);
      const sheets = await readSpreadsheetFile(new File([blob], file.name, { type: blob.type }));
      // Reuse the ids in the file record so the listing points at the restored sheets.
      const restored = sheets.map((sheet, index) => ({ ...sheet, id: file.sheetIds[index] ?? sheet.id }));
      const duplicateIssues = findImportDuplicates(
        workbook,
        [{ fileName: file.name, contentHash: file.contentHash ?? "", sheets: restored }],
        files.filter((item) => item.id !== file.id),
      );
      if (duplicateIssues.length && !window.confirm(
        `Potential duplicates were found:\n\n${duplicateIssues.map((issue) => `• ${issue}`).join("\n")}\n\nRestore them anyway? Duplicate data will be kept.`,
      )) {
        setNotice("Restore cancelled. No sheets were added.");
        return;
      }
      const result = book.addSheets(restored);
      if (!result.workbook) throw new Error("The workbook is still loading.");
      setNotice(`Restored ${file.name} from its saved original.`);
    } catch (error) {
      setNotice(
        `${file.name} is listed, but its sheet could not be restored: ${
          error instanceof Error ? error.message : "the saved original is unavailable."
        } Delete it from All CSV Files and upload it again.`,
      );
    } finally {
      setIsLoading(false);
    }
  }

  async function signOut() {
    setIsSigningOut(true);
    try {
      const response = await fetch("/api/auth/logout", { method: "POST" });
      if (!response.ok) {
        setNotice("Could not sign out. Please try again.");
        setIsSigningOut(false);
        return;
      }
      router.replace("/");
    } catch {
      setNotice("Could not reach the sign-out service. Check your connection.");
      setIsSigningOut(false);
    }
  }

  const committed = book.committed;
  const exportFile = useCallback(
    async (format: "xlsx" | "csv", targetSheetId?: string) => {
      if (!committed) return;
      if (format === "xlsx") await downloadXlsx(committed);
      else {
        const target = findSheet(committed, targetSheetId ?? committed.activeSheetId);
        if (target) await downloadCsv(committed, target);
      }
    },
    [committed],
  );

  const previewIndex = useMemo(() => {
    if (!workbook || !sheet) {
      return {
        headers: [],
        headerStyles: [] as CSSProperties[],
        rows: [] as Array<{ key: number; values: string[] }>,
        columns: [] as number[],
        view: null,
      };
    }
    const used = usedRange(sheet);
    if (!used) {
      return {
        headers: [],
        headerStyles: [] as CSSProperties[],
        rows: [] as Array<{ key: number; values: string[] }>,
        columns: [] as number[],
        view: null,
      };
    }

    const view = buildSheetView(workbook, sheet);
    const headerRow = Math.max(0, Math.min(used.r2, detectHeaderRow(sheet) - 1));
    const columns = Array.from({ length: used.c2 - used.c1 + 1 }, (_, index) => used.c1 + index);
    const headerDisplays = columns.map((col) => view.display(headerRow, col));
    const headers = headerDisplays.map((display, index) => display.text || `Column ${columns[index] + 1}`);
    const headerStyles = headerDisplays.map((display) => cellCss(display.style, display.isNumber, display.isError));
    const dataRowIndexes = new Set<number>();
    for (const address of Object.keys(sheet.cells)) {
      const cell = parseA1(address);
      if (cell && cell.row > headerRow && cell.row <= used.r2) dataRowIndexes.add(cell.row);
    }

    const rows: Array<{ key: number; values: string[] }> = [];
    for (const row of [...dataRowIndexes].sort((a, b) => a - b)) {
      const displays = columns.map((col) => view.display(row, col));
      const values = displays.map((display) => display.text);
      if (values.every((value) => !value)) continue;
      rows.push({ key: row, values });
    }
    return { headers, headerStyles, rows, columns, view };
  }, [workbook, sheet]);

  const preview = useMemo(() => {
    const query = deferredSearch.trim().toLowerCase();
    const rows: PreviewRow[] = [];
    let matchCount = 0;
    for (const row of previewIndex.rows) {
      if (query && !row.values.some((value) => value.toLowerCase().includes(query))) continue;
      matchCount++;
      const view = previewIndex.view;
      if (rows.length >= PREVIEW_LIMIT || !view) continue;
      rows.push({
        key: row.key,
        values: row.values,
        styles: previewIndex.columns.map((col) => {
          const display = view.display(row.key, col);
          return cellCss(display.style, display.isNumber, display.isError);
        }),
      });
    }
    return {
      headers: previewIndex.headers,
      headerStyles: previewIndex.headerStyles,
      rows,
      totalRows: previewIndex.rows.length,
      matchCount,
      columns: previewIndex.columns.length,
    };
  }, [previewIndex, deferredSearch]);

  const activeUsed = sheet ? usedRange(sheet) : null;
  const dataRows = preview.totalRows;
  const activeFile = files.find((file) => file.sheetIds.includes(sheetId ?? ""));
  const canDownload = !!committed && !book.preview && !aiBusy && !isLoading;

  async function downloadUpdatedExcel() {
    if (!committed || !canDownload) return;
    const baseName = activeFile?.name.replace(/\.[^.]+$/, "") ?? committed.name;
    try {
      await downloadXlsx(committed, `${baseName}-updated`);
      setNotice(`Downloaded ${baseName}-updated.xlsx with the current workbook changes and formatting.`);
    } catch (error) {
      setNotice(error instanceof Error ? error.message : "The updated Excel file could not be created.");
    }
  }

  async function downloadUpdatedCsv() {
    if (!committed || !canDownload) return;
    const currentSheet = findSheet(committed, committed.activeSheetId);
    if (!currentSheet) return;
    try {
      await downloadCsv(committed, currentSheet);
      setNotice(`Downloaded ${currentSheet.name}.csv with the current sheet values. CSV does not include formatting.`);
    } catch (error) {
      setNotice(error instanceof Error ? error.message : "The updated CSV file could not be created.");
    }
  }

  async function downloadFileWorkbook(file: WorkbookFileRecord) {
    if (!committed || !canDownload) return;
    const sheetIds = new Set(file.sheetIds);
    const sheets = committed.sheets.filter((item) => sheetIds.has(item.id));
    if (!sheets.length) {
      setNotice(`${file.name} has no sheets in the current workbook. Open the file to restore its saved data, then download it.`);
      return;
    }
    const baseName = file.name.replace(/\.[^.]+$/, "") || file.name;
    const fileWorkbook: Workbook = {
      ...committed,
      name: baseName,
      sheets,
      activeSheetId: sheets.some((item) => item.id === committed.activeSheetId) ? committed.activeSheetId : sheets[0].id,
    };
    try {
      if (file.kind === "csv") {
        await downloadCsv(fileWorkbook, sheets[0]);
        setNotice(`Downloaded ${baseName}.csv with its current data. CSV does not include formatting.`);
      } else {
        await downloadXlsx(fileWorkbook, `${baseName}-updated`);
        setNotice(`Downloaded ${baseName}-updated.xlsx with its current sheet data, formulas, and formatting.`);
      }
    } catch (error) {
      setNotice(error instanceof Error ? error.message : `Could not download the updated ${file.name}.`);
    }
  }

  /** The most recent edit to any of a file's sheets, from the loaded sheet history. */
  function latestSheetEdit(file: WorkbookFileRecord) {
    let latest: { by: string; at: string; team?: boolean } | undefined;
    for (const id of file.sheetIds) {
      const edit = sheetEdits[id];
      if (edit && (!latest || edit.at > latest.at)) latest = edit;
    }
    return latest;
  }

  /** From the change history: open the sheet and select the changed cell. */
  function jumpToCell(targetSheetId: string, cell: string) {
    const ref = parseA1(cell);
    if (!workbook?.sheets.some((item) => item.id === targetSheetId)) {
      setNotice("That sheet is no longer in the team sheets.");
      return;
    }
    if (targetSheetId !== sheetId) book.setActiveSheet(targetSheetId);
    if (ref) setSelectionState({ sheetId: targetSheetId, value: { anchor: ref, focus: ref } });
    setHistoryOpen(false);
    window.requestAnimationFrame(() =>
      document.querySelector(".workbook-card")?.scrollIntoView({ behavior: "smooth", block: "start" }),
    );
  }

  /** Members in the team sheets may delete only files they added. */
  function isOwnFile(file: WorkbookFileRecord) {
    const owner = file.uploadedBy ?? file.publishedBy;
    return !!owner && owner.toLowerCase() === email.toLowerCase();
  }

  /** One file in the sidebar. Files in the list this view doesn't show open by switching views. */
  function renderFileRow(file: WorkbookFileRecord, current: boolean, list: "team" | "drafts") {
    // Drafts are all the member's own, so only team files name who added them.
    const author = list === "team" ? authorLabel(file, teamEmail, current ? latestSheetEdit(file) : undefined) : "";
    const isDraft = list === "drafts";
    return (
      <div className="sidebar-file-entry" key={file.id}>
        <div className="sidebar-file-row">
          <button
            className={`sidebar-file-button${current && file.sheetIds.includes(sheetId ?? "") ? " selected" : ""}`}
            type="button"
            title={author ? `${file.name} — ${author}${file.publishedAt ?? file.uploadedAt ? `, ${fullTime(file.publishedAt ?? file.uploadedAt)}` : ""}` : file.name}
            onClick={() => (current ? selectFile(file) : onOpen?.(list, file.id))}
          >
            <FileIcon />
            <span className="sidebar-file-text">
              <span className="sidebar-file-name">{file.name}</span>
              {author && <small className="sidebar-file-author">{author}</small>}
              {isDraft && (
                <small className={`sidebar-file-author${file.liveAt ? " is-live" : ""}`}>
                  {file.liveAt ? `Live · ${relativeTime(file.liveAt)}` : "Draft · not live"}
                </small>
              )}
            </span>
          </button>
          {current && (
            <button
              className="sidebar-file-download-icon"
              type="button"
              title={`Download updated ${file.name}`}
              aria-label={`Download updated ${file.name}`}
              disabled={!canDownload || deletingFileId !== null}
              onClick={() => void downloadFileWorkbook(file)}
            >
              <DownloadIcon />
            </button>
          )}
          {current && (!teamView || isOwnFile(file)) && (
            <button
              className="sidebar-file-delete"
              type="button"
              title={`Delete ${file.name}`}
              aria-label={`Delete ${file.name}`}
              disabled={deletingFileId !== null}
              onClick={() => void deleteFile(file)}
            >
              <TrashIcon />
            </button>
          )}
        </div>
        {isDraft && (
          <div className="sidebar-file-actions">
            <button
              className="go-live-button"
              type="button"
              title={file.liveAt ? `Update ${file.name} on the team sheets` : `Put ${file.name} live on the team sheets`}
              disabled={publishingFileId !== null || deletingFileId !== null}
              onClick={() => void publishFile(file)}
            >
              {publishingFileId === file.id ? "Going live…" : file.liveAt ? "Update live copy" : "Go live"}
            </button>
          </div>
        )}
      </div>
    );
  }

  return (
    <div className={`dashboard-shell has-ai-dock${aiDockOpen ? " ai-dock-open" : ""}`}>
      <aside className="dashboard-sidebar">
        <Link className="brand dashboard-brand" href="/dashboard" aria-label="CampnAi dashboard">
          <BrandMark />
          <span className="brand-name">CampnAi</span>
        </Link>
        <p className="sidebar-label">WORKSPACE</p>
        <a className="sidebar-link active" href="#upload-title" aria-current="page">
          <GridIcon />
          <span>Upload &amp; Search</span>
        </a>
        {isTeamAccount ? (
          <section className="sidebar-files">
            <button
              className="sidebar-files-toggle"
              id="csv-files-heading"
              type="button"
              aria-expanded={filesExpanded}
              aria-controls="csv-file-list"
              onClick={() => setFilesExpanded((expanded) => !expanded)}
            >
              <FolderIcon />
              <span>Team sheets</span>
              <span className="sidebar-files-count">{files.length}</span>
              <ChevronIcon expanded={filesExpanded} />
            </button>
            {filesExpanded && (
              <div className="sidebar-file-list" id="csv-file-list">
                {files.length ? files.map((file) => renderFileRow(file, true, "team")) : (
                  <p className="sidebar-files-empty">Uploaded files will appear here.</p>
                )}
                <button type="button" className="sidebar-upload-button" onClick={() => fileInput.current?.click()}>
                  <UploadIcon />
                  Upload a file
                </button>
              </div>
            )}
          </section>
        ) : (
          <>
            <section className="sidebar-files">
              <p className="sidebar-files-heading">
                <FolderIcon />
                <span>Team sheets</span>
                <span className="sidebar-files-count">{(teamView ? files : otherFiles).length}</span>
              </p>
              <div className="sidebar-file-list">
                {(teamView ? files : otherFiles).length
                  ? (teamView ? files : otherFiles).map((file) => renderFileRow(file, teamView, "team"))
                  : <p className="sidebar-files-empty">No team files yet.</p>}
                {teamView && (
                  <button type="button" className="sidebar-upload-button" onClick={() => fileInput.current?.click()}>
                    <UploadIcon />
                    Upload to team sheets
                  </button>
                )}
              </div>
            </section>
            <section className="sidebar-files">
              <p className="sidebar-files-heading">
                <FileIcon />
                <span>My drafts</span>
                <span className="sidebar-files-count">{(teamView ? otherFiles : files).length}</span>
              </p>
              <div className="sidebar-file-list">
                {(teamView ? otherFiles : files).length
                  ? (teamView ? otherFiles : files).map((file) => renderFileRow(file, !teamView, "drafts"))
                  : <p className="sidebar-files-empty">Only you see drafts until you press Go live.</p>}
                <button
                  type="button"
                  className="sidebar-upload-button"
                  onClick={() => (teamView ? onOpen?.("drafts") : fileInput.current?.click())}
                >
                  <UploadIcon />
                  {teamView ? "Open my drafts" : "Upload a draft"}
                </button>
              </div>
            </section>
          </>
        )}
        <div className="sidebar-bottom">
          <div className="user-chip">
            <span className="user-avatar" aria-hidden="true">{email.charAt(0).toUpperCase()}</span>
            <span className="user-email">{email}</span>
          </div>
          <button className="signout-button" type="button" onClick={signOut} disabled={isSigningOut}>
            <SignOutIcon />
            {isSigningOut ? "Signing out…" : "Sign out"}
          </button>
        </div>
      </aside>

      <main className="dashboard-main">
        <header className="dashboard-topbar">
          <div className="breadcrumbs">
            <span>CampnAi</span>
            <span aria-hidden="true">/</span>
            <strong>{isTeamAccount || teamView ? "Team sheets" : "My drafts"}</strong>
          </div>
          <div className="secure-badge">
            <LockIcon />
            <span>
              AI automator powered by{" "}
              {aiProvider === "gemini" ? "Google Gemini" : aiProvider === "anthropic" ? "Claude" : aiProvider === "openai" ? "OpenAI" : "your configured AI provider"}
            </span>
          </div>
        </header>

        <section className="dashboard-content">
          <div className="dashboard-heading">
            <div>
              <p className="dashboard-eyebrow">
                {isTeamAccount || teamView ? "TEAM SHEETS" : "MY DRAFTS · ONLY YOU SEE THESE"}
              </p>
              <h1>Upload &amp; Search</h1>
              <p className="dashboard-subtitle">
                {isTeamAccount || teamView
                  ? "Shared with everyone at CampnAi. Changes save for the whole team, and each sheet shows who last edited it."
                  : "Private drafts. Press Go live on a file to put it on the team sheets."}
              </p>
            </div>
            <button type="button" className="browse-button automator-jump" onClick={() => setAiDockOpen(true)}>
              Open AI Automator
            </button>
          </div>

          <div className="stats-grid" aria-label="CSV summary">
            <div className="stat-card">
              <span className="stat-icon blue-icon"><RowsIcon /></span>
              <div>
                <span className="stat-label">Total rows</span>
                <strong>{dataRows.toLocaleString()}</strong>
              </div>
            </div>
            <div className="stat-card">
              <span className="stat-icon purple-icon"><ColumnsIcon /></span>
              <div>
                <span className="stat-label">Columns</span>
                <strong>{preview.columns.toLocaleString()}</strong>
              </div>
            </div>
            <div className="stat-card file-stat">
              <span className="stat-icon green-icon"><FileIcon /></span>
              <div className="file-stat-copy">
                <span className="stat-label">Current file</span>
                <strong title={activeFile?.name ?? sheet?.name ?? ""}>
                  {activeFile?.name ?? (activeUsed ? sheet?.name : "No file uploaded")}
                </strong>
              </div>
            </div>
          </div>

          <section className="workspace-card upload-card" aria-labelledby="upload-title">
            <div className="section-heading">
              <div>
                <h2 id="upload-title">Your CampnAi data here</h2>
                <p>Upload CSV or Excel files, or import a Google Sheet with all of its tabs.</p>
              </div>
            </div>
            <div
              className={`drop-zone${isDragging ? " is-dragging" : ""}`}
              onDragEnter={(event) => {
                event.preventDefault();
                setIsDragging(true);
              }}
              onDragOver={(event) => event.preventDefault()}
              onDragLeave={(event) => {
                if (!event.currentTarget.contains(event.relatedTarget as Node | null)) setIsDragging(false);
              }}
              onDrop={handleDrop}
            >
              <input
                ref={fileInput}
                className="visually-hidden"
                id="csv-file"
                type="file"
                accept=".csv,.xlsx,.xlsm,text/csv"
                multiple
                onChange={handleFileChange}
              />
              <span className="upload-icon"><UploadIcon /></span>
              <p className="drop-title">
                {isLoading ? "Reading your file…" : "Drop your CSV or Excel files here"}
              </p>
              <p className="drop-hint">
                or choose files from your computer · Up to 10 MB each · CSV files contain one sheet; use an Excel (.xlsx) file or Google Sheets link to import all tabs.
              </p>
              <label className="browse-button" htmlFor="csv-file">
                {activeFile ? "Choose more files" : "Choose files"}
              </label>
            </div>
            <form
              className="google-import"
              onSubmit={(event) => {
                event.preventDefault();
                void importGoogleSheet();
              }}
            >
              <label htmlFor="google-sheet-link">Import all tabs from a Google Sheet</label>
              <div className="google-import-row">
                <input
                  id="google-sheet-link"
                  type="url"
                  inputMode="url"
                  placeholder="https://docs.google.com/spreadsheets/d/…"
                  value={googleLink}
                  onChange={(event) => setGoogleLink(event.target.value)}
                  disabled={isFetchingLink || isLoading}
                />
                <button type="submit" className="browse-button" disabled={!googleLink.trim() || isFetchingLink || isLoading}>
                  {isFetchingLink ? "Importing…" : "Import"}
                </button>
              </div>
              <p className="drop-hint">The sheet must be shared as “Anyone with the link can view”.</p>
            </form>
            <p className="privacy-note">
              <LockIcon />
              {isTeamAccount || teamView
                ? "Files uploaded here are shared with everyone at CampnAi and show who added them. The AI assistant receives workbook context only when you ask."
                : "Your drafts stay private until you press Go live. The AI assistant receives workbook context only when you ask."}
            </p>
          </section>

          {shownNotice && (
            <p className="workspace-notice" role="status" aria-live="polite">
              <span>{shownNotice}</span>
              <button
                type="button"
                aria-label="Dismiss message"
                onClick={() => {
                  setNotice("");
                  setFileError("");
                  book.clearSaveError();
                  book.clearLoadError();
                }}
              >
                ×
              </button>
            </p>
          )}

          {workbook && sheet ? (
            <>
              <section className="workspace-card results-card" aria-labelledby="search-title">
                <div className="section-heading results-heading">
                  <div>
                    <h2 id="search-title">Search your data</h2>
                    <p>
                      {preview.totalRows
                        ? `${preview.matchCount.toLocaleString()} of ${preview.totalRows.toLocaleString()} rows`
                        : "Upload a CSV to start searching"}
                    </p>
                  </div>
                  <div className="results-toolbar">
                    <label className="search-box">
                      <SearchIcon />
                      <input
                        type="search"
                        value={search}
                        onChange={(event) => setSearch(event.currentTarget.value)}
                        placeholder="Search all columns…"
                        aria-label="Search current sheet"
                        disabled={!preview.headers.length}
                      />
                      {search && (
                        <button
                          type="button"
                          className="clear-search"
                          aria-label="Clear search"
                          onClick={() => setSearch("")}
                        >
                          ×
                        </button>
                      )}
                    </label>
                    <div className="results-download-actions">
                      <button type="button" className="browse-button" onClick={() => void downloadUpdatedExcel()} disabled={!canDownload}>
                        Download updated Excel
                      </button>
                      <button type="button" className="clear-button" onClick={() => void downloadUpdatedCsv()} disabled={!canDownload || !preview.headers.length}>
                        Download CSV
                      </button>
                    </div>
                  </div>
                </div>
                {preview.headers.length ? (
                  <>
                    <div className="table-scroll">
                      <table className="data-table">
                        <thead>
                          <tr>
                            <th className="row-number">#</th>
                            {preview.headers.map((header, index) => <th key={`${header}-${index}`} style={preview.headerStyles[index]}>{header}</th>)}
                          </tr>
                        </thead>
                        <tbody>
                          {preview.rows.map((row) => (
                            <tr key={row.key}>
                              <td className="row-number">{row.key + 1}</td>
                              {row.values.map((value, index) => (
                                <td key={`${row.key}-${index}`} title={value} style={row.styles[index]}>
                                  {value === "" ? "—" : value}
                                </td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                    {preview.matchCount > PREVIEW_LIMIT && (
                      <p className="preview-limit">
                        Showing the first {PREVIEW_LIMIT} of {preview.matchCount.toLocaleString()} matching rows.
                      </p>
                    )}
                    {!preview.rows.length && (
                      <div className="empty-results">
                        <SearchIcon />
                        <strong>No matching rows</strong>
                        <span>Try a different search term.</span>
                      </div>
                    )}
                  </>
                ) : (
                  <div className="empty-results">
                    <RowsIcon />
                    <strong>Your CSV preview will appear here</strong>
                    <span>Upload a file above, then search across every column.</span>
                  </div>
                )}
              </section>

              <details className="editor-disclosure" open>
                <summary>
                  <span>
                    <strong>Spreadsheet editor</strong>
                    <small>Switch between every imported sheet and edit cells, formulas, and formatting.</small>
                  </span>
                  <span className="editor-disclosure-toggle" aria-hidden="true" />
                </summary>
                <div className="editor-section">
                  <WorkbookPanel
                    workbook={workbook}
                    sheet={sheet}
                    preview={book.preview}
                    saveState={book.saveState}
                    locked={aiBusy}
                    canUndo={book.canUndo}
                    canRedo={book.canRedo}
                    selection={selection}
                    onSelectionChange={setSelection}
                    apply={book.apply}
                    undo={book.undo}
                    redo={book.redo}
                    confirmPreview={book.confirmPreview}
                    discardPreview={book.discardPreview}
                    setActiveSheet={book.setActiveSheet}
                    addSheets={book.addSheets}
                    files={files}
                    lastEdit={lastEdit}
                    onShowHistory={isTeamAccount || teamView ? () => setHistoryOpen(true) : undefined}
                    onImportedFile={registerImportedFile}
                    notify={setNotice}
                  />
                </div>
              </details>
            </>
          ) : book.loadError ? (
            <section className="workspace-card">
              <p className="empty-results">{book.loadError}</p>
              <button type="button" className="clear-button" onClick={() => window.location.reload()}>Retry</button>
            </section>
          ) : (
            <section className="workspace-card"><p className="empty-results">Loading your workbook…</p></section>
          )}
          <p className="dashboard-footnote">
            When MongoDB is configured, workbook data and uploaded files sync across the team; each visit starts a new AI chat.
            CSV exports contain raw values; use Excel (.xlsx) to preserve formatting and formulas.
          </p>
        </section>
      </main>

      {/* The AI automator stays docked on the right; on narrow screens it slides in. */}
      {historyOpen && (
        <ChangeHistory
          sheetId={sheetId}
          sheetName={sheet?.name}
          me={email}
          teamEmail={teamEmail}
          onClose={() => setHistoryOpen(false)}
          onJump={jumpToCell}
        />
      )}
      <aside className="ai-dock" id="ai-automator" aria-label="AI automator">
        <button type="button" className="ai-dock-close" aria-label="Close AI automator" onClick={() => setAiDockOpen(false)}>
          ×
        </button>
        {committed && sheet ? (
          <AssistantPanel
            aiProvider={aiProvider}
            workbook={committed}
            sheet={findSheet(committed, committed.activeSheetId) ?? sheet}
            selectionRange={rangeToA1(selectionRange(selection))}
            previewPending={!!book.preview}
            store={book.store}
            onSendingChange={setAiBusy}
            applyConfirmed={book.applyConfirmed}
            undo={book.undo}
            exportFile={exportFile}
            icons={{ sparkle: <SparkleIcon />, send: <SendIcon />, lock: <LockIcon /> }}
          />
        ) : (
          <div className="ai-dock-loading">
            <SparkleIcon />
            <p>{book.loadError ? "The AI automator will be ready once your workbook loads." : "Loading the AI automator…"}</p>
          </div>
        )}
      </aside>
      {aiDockOpen && <button type="button" className="ai-dock-backdrop" aria-label="Close AI automator" onClick={() => setAiDockOpen(false)} />}
    </div>
  );
}

/** "Added by asha · 2h ago" or "Updated by asha · 5m ago" for files put live by a member. */
function authorLabel(
  file: WorkbookFileRecord,
  teamEmail: string,
  latestEdit?: { by: string; at: string; team?: boolean },
) {
  // A change to the file's sheets after it was added: show who updated it.
  const addedAt = file.publishedAt ?? file.uploadedAt;
  if (latestEdit && addedAt && latestEdit.at > addedAt) {
    return `Updated by ${personName(latestEdit.by, { team: latestEdit.team || latestEdit.by.toLowerCase() === teamEmail })}`;
  }
  if (file.publishedBy) {
    const updated = !!file.firstPublishedAt && !!file.publishedAt && file.firstPublishedAt !== file.publishedAt;
    return `${updated ? "Updated" : "Added"} by ${personName(file.publishedBy)}`;
  }
  if (file.uploadedBy && file.workspaceScope !== "personal") {
    return `Added by ${personName(file.uploadedBy, { team: file.uploadedBy.toLowerCase() === teamEmail })}`;
  }
  return "";
}

function BrandMark() {
  return (
    <svg className="brand-mark" viewBox="0 0 44 44" fill="none" aria-hidden="true">
      <path d="M5 8 39 3 26 40 20 24 5 8Z" fill="#17264A" />
      <path d="m5 8 21 16-6 0L5 8Z" fill="#6577A7" />
      <path d="m26 24 13-21-19 21 6 0Z" fill="#9BA9CB" />
    </svg>
  );
}

function GridIcon() {
  return (
    <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <rect x="3.2" y="3.2" width="5.4" height="5.4" rx="1" stroke="currentColor" strokeWidth="1.5" />
      <rect x="11.4" y="3.2" width="5.4" height="5.4" rx="1" stroke="currentColor" strokeWidth="1.5" />
      <rect x="3.2" y="11.4" width="5.4" height="5.4" rx="1" stroke="currentColor" strokeWidth="1.5" />
      <rect x="11.4" y="11.4" width="5.4" height="5.4" rx="1" stroke="currentColor" strokeWidth="1.5" />
    </svg>
  );
}

function RowsIcon() {
  return (
    <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <path d="M3 5.2h14M3 10h14M3 14.8h14" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" />
      <circle cx="5" cy="5.2" r=".7" fill="currentColor" />
      <circle cx="5" cy="10" r=".7" fill="currentColor" />
      <circle cx="5" cy="14.8" r=".7" fill="currentColor" />
    </svg>
  );
}

function ColumnsIcon() {
  return (
    <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <rect x="3" y="3.2" width="14" height="13.6" rx="1.7" stroke="currentColor" strokeWidth="1.5" />
      <path d="M8 3.5v13M12.5 3.5v13" stroke="currentColor" strokeWidth="1.5" />
    </svg>
  );
}

function FileIcon() {
  return (
    <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <path d="M5.2 2.8h6.2l3.4 3.4v10.9H5.2V2.8Z" stroke="currentColor" strokeWidth="1.5" strokeLinejoin="round" />
      <path d="M11.2 3v3.6h3.4M7.6 10h4.8M7.6 13h4.8" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
    </svg>
  );
}

function TrashIcon() {
  return (
    <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <path d="M3.8 5.6h12.4M8 5.6V3.8h4v1.8M5.4 5.6l.7 10.6h7.8l.7-10.6M8.4 8.6v5M11.6 8.6v5" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

function DownloadIcon() {
  return (
    <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <path d="M10 3.5v8.2m0 0 3.1-3.1M10 11.7 6.9 8.6M4 13.2v2.3c0 .8.7 1.5 1.5 1.5h9c.8 0 1.5-.7 1.5-1.5v-2.3" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

function FolderIcon() {
  return (
    <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <path d="M2.8 5.2c0-.8.6-1.4 1.4-1.4h4l1.6 1.7h6c.8 0 1.4.6 1.4 1.4v7.9c0 .8-.6 1.4-1.4 1.4H4.2c-.8 0-1.4-.6-1.4-1.4V5.2Z" stroke="currentColor" strokeWidth="1.4" strokeLinejoin="round" />
      <path d="M3.3 7h13.4" stroke="currentColor" strokeWidth="1.4" />
    </svg>
  );
}

function ChevronIcon({ expanded }: { expanded: boolean }) {
  return (
    <svg className={`sidebar-chevron${expanded ? " is-expanded" : ""}`} viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <path d="m5 7.5 5 5 5-5" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

function UploadIcon() {
  return (
    <svg viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path d="M12 15V4m0 0L7.8 8.2M12 4l4.2 4.2M5 14.5v4.2c0 .7.6 1.3 1.3 1.3h11.4c.7 0 1.3-.6 1.3-1.3v-4.2" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

function LockIcon() {
  return (
    <svg viewBox="0 0 18 18" fill="none" aria-hidden="true">
      <rect x="3.5" y="7.5" width="11" height="8" rx="1.7" stroke="currentColor" strokeWidth="1.4" />
      <path d="M5.8 7.5V5.3a3.2 3.2 0 0 1 6.4 0v2.2" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
    </svg>
  );
}

function SearchIcon() {
  return (
    <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <circle cx="8.7" cy="8.7" r="5.5" stroke="currentColor" strokeWidth="1.6" />
      <path d="m12.8 12.8 4 4" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" />
    </svg>
  );
}

function SignOutIcon() {
  return (
    <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <path d="M8 4H4.8c-.7 0-1.3.6-1.3 1.3v9.4c0 .7.6 1.3 1.3 1.3H8m4-2.8 3.2-3.2L12 6.8M7 10h8" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

function SparkleIcon() {
  return (
    <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <path d="m10 2 1.6 5.2L17 9l-5.4 1.7L10 16l-1.6-5.3L3 9l5.4-1.8L10 2Z" stroke="currentColor" strokeWidth="1.4" strokeLinejoin="round" />
      <path d="m16 13 .7 2.2L19 16l-2.3.8L16 19l-.7-2.2L13 16l2.3-.8L16 13Z" fill="currentColor" />
    </svg>
  );
}

function SendIcon() {
  return (
    <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <path d="m3 9 14-6-4.3 14-2.5-5.1L3 9Z" stroke="currentColor" strokeWidth="1.5" strokeLinejoin="round" />
      <path d="m10.2 11.9 3.7-4" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
    </svg>
  );
}

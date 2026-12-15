"use client";

import Link from "next/link";
import { useRouter } from "next/navigation";
import { useCallback, useRef, useState, type ChangeEvent, type DragEvent } from "react";
import { rangeToA1 } from "@/lib/workbook/address";
import { detectHeaderRow, findSheet, usedRange } from "@/lib/workbook/model";
import { AssistantPanel } from "./assistant-panel";
import { selectionRange, type GridSelection } from "./sheet-grid";
import { useWorkbook } from "./use-workbook";
import { WorkbookPanel } from "./workbook-panel";
import { downloadCsv, downloadXlsx, readSpreadsheetFile } from "./workbook-io";

type AIProvider = "openai" | "anthropic" | "gemini" | null;

const START: GridSelection = { anchor: { row: 0, col: 0 }, focus: { row: 0, col: 0 } };

export default function DashboardClient({
  email,
  aiProvider,
}: {
  email: string;
  aiProvider: AIProvider;
}) {
  const router = useRouter();
  const fileInput = useRef<HTMLInputElement>(null);
  const book = useWorkbook(email.toLowerCase());
  const [selectionState, setSelectionState] = useState<{ sheetId: string | undefined; value: GridSelection }>({ sheetId: undefined, value: START });
  const [notice, setNotice] = useState("");
  const [isLoading, setIsLoading] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const [isSigningOut, setIsSigningOut] = useState(false);
  const [aiBusy, setAiBusy] = useState(false);

  const workbook = book.workbook;
  const sheet = book.activeSheet;
  const sheetId = sheet?.id;

  // Selection belongs to one sheet; switching sheets starts at A1.
  const selection = selectionState.sheetId === sheetId ? selectionState.value : START;
  const setSelection = useCallback((value: GridSelection) => setSelectionState({ sheetId, value }), [sheetId]);
  const shownNotice = notice || book.saveError;

  async function importFile(file: File | undefined) {
    if (!file) return;
    setNotice("");
    setIsLoading(true);
    try {
      const sheets = await readSpreadsheetFile(file);
      const notes = book.addSheets(sheets);
      const rows = sheets.reduce((sum, s) => sum + Math.max(0, (usedRange(s)?.r2 ?? 0)), 0);
      setNotice([`Loaded ${rows.toLocaleString()} rows from ${file.name}${sheets.length > 1 ? ` into ${sheets.length} sheets` : ""}.`, ...notes].join(" "));
    } catch (error) {
      setNotice(error instanceof Error ? error.message : "Could not read this file.");
    } finally {
      setIsLoading(false);
    }
  }

  function handleFileChange(event: ChangeEvent<HTMLInputElement>) {
    void importFile(event.currentTarget.files?.[0]);
    event.currentTarget.value = "";
  }

  function handleDrop(event: DragEvent<HTMLDivElement>) {
    event.preventDefault();
    setIsDragging(false);
    if (book.preview || aiBusy) {
      setNotice("Finish the current AI change first.");
      return;
    }
    void importFile(event.dataTransfer.files[0]);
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

  const used = sheet ? usedRange(sheet) : null;
  const dataRows = sheet && used ? Math.max(0, used.r2 + 1 - detectHeaderRow(sheet)) : 0;
  const columns = used ? used.c2 + 1 : 0;

  return (
    <div className="dashboard-shell">
      <aside className="dashboard-sidebar">
        <Link className="brand dashboard-brand" href="/dashboard" aria-label="CampnAi dashboard">
          <BrandMark />
          <span className="brand-name">CampnAi</span>
        </Link>
        <p className="sidebar-label">WORKSPACE</p>
        <a className="sidebar-link active" href="#workbook-title" aria-current="page">
          <GridIcon />
          <span>Sheets &amp; AI</span>
        </a>
        <div className="sidebar-bottom">
          <div className="user-chip">
            <span className="user-avatar" aria-hidden="true">
              {email.charAt(0).toUpperCase()}
            </span>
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
            <span>Workspace</span>
            <span aria-hidden="true">/</span>
            <strong>Sheets &amp; AI</strong>
          </div>
          <div className="secure-badge">
            <LockIcon />
            <span>AI context sent only when you ask</span>
          </div>
        </header>

        <section className="dashboard-content wide">
          <div className="dashboard-heading">
            <div>
              <p className="dashboard-eyebrow">TEAM WORKSPACE</p>
              <h1>Sheets &amp; AI assistant</h1>
              <p className="dashboard-subtitle">
                Upload, edit and format your CampnAi data, or just tell the assistant what you need.
              </p>
            </div>
          </div>

          <div className="stats-grid" aria-label="Sheet summary">
            <div className="stat-card">
              <span className="stat-icon blue-icon"><RowsIcon /></span>
              <div>
                <span className="stat-label">Data rows</span>
                <strong>{dataRows.toLocaleString()}</strong>
              </div>
            </div>
            <div className="stat-card">
              <span className="stat-icon purple-icon"><ColumnsIcon /></span>
              <div>
                <span className="stat-label">Columns</span>
                <strong>{columns.toLocaleString()}</strong>
              </div>
            </div>
            <div className="stat-card file-stat">
              <span className="stat-icon green-icon"><FileIcon /></span>
              <div className="file-stat-copy">
                <span className="stat-label">Sheets</span>
                <strong title={workbook?.sheets.map((s) => s.name).join(", ")}>
                  {workbook ? `${workbook.sheets.length} · ${sheet?.name ?? ""}` : "Loading…"}
                </strong>
              </div>
            </div>
          </div>

          <section className="workspace-card upload-card compact" aria-labelledby="upload-title">
            <div
              className={`drop-zone slim${isDragging ? " is-dragging" : ""}`}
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
                onChange={handleFileChange}
              />
              <span className="upload-icon"><UploadIcon /></span>
              <div className="drop-copy">
                <p className="drop-title" id="upload-title">
                  {isLoading ? "Reading your file…" : "Drop a CSV or Excel file to add it as a sheet"}
                </p>
                <p className="drop-hint">Up to 10 MB · Excel files keep their formatting</p>
              </div>
              <label className="browse-button" htmlFor="csv-file">Choose file</label>
            </div>
          </section>

          {shownNotice && (
            <p className="workspace-notice" role="status" aria-live="polite">
              <span>{shownNotice}</span>
              <button
                type="button"
                aria-label="Dismiss message"
                onClick={() => {
                  setNotice("");
                  book.clearSaveError();
                }}
              >
                ×
              </button>
            </p>
          )}

          {workbook && sheet ? (
            <div className="workspace-split">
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
                notify={setNotice}
              />
              {committed && (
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
              )}
            </div>
          ) : book.loadError ? (
            <section className="workspace-card">
              <p className="empty-results">{book.loadError}</p>
              <button type="button" className="clear-button" onClick={() => window.location.reload()}>Retry</button>
            </section>
          ) : (
            <section className="workspace-card"><p className="empty-results">Loading your workbook…</p></section>
          )}
          <p className="dashboard-footnote">
            Your workbook is saved to the shared team workspace. Chat history remains saved in this browser.
          </p>
        </section>
      </main>
    </div>
  );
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

"use client";

import Papa from "papaparse";
import Link from "next/link";
import { useRouter } from "next/navigation";
import { useMemo, useRef, useState, type ChangeEvent, type DragEvent } from "react";

type CsvRow = Record<string, string>;

const MAX_FILE_SIZE = 10 * 1024 * 1024;
const MAX_PREVIEW_ROWS = 100;

export default function DashboardClient({ email }: { email: string }) {
  const router = useRouter();
  const fileInput = useRef<HTMLInputElement>(null);
  const [fileName, setFileName] = useState("");
  const [headers, setHeaders] = useState<string[]>([]);
  const [rows, setRows] = useState<CsvRow[]>([]);
  const [query, setQuery] = useState("");
  const [notice, setNotice] = useState("");
  const [isLoading, setIsLoading] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const [isSigningOut, setIsSigningOut] = useState(false);

  const filteredRows = useMemo(() => {
    const search = query.trim().toLocaleLowerCase();
    if (!search) {
      return rows;
    }
    return rows.filter((row) =>
      headers.some((header) =>
        (row[header] ?? "").toLocaleLowerCase().includes(search),
      ),
    );
  }, [headers, query, rows]);

  function loadCsv(file: File | undefined) {
    if (!file) {
      return;
    }

    setNotice("");
    if (!file.name.toLocaleLowerCase().endsWith(".csv")) {
      setNotice("Choose a CSV file to upload.");
      return;
    }
    if (file.size > MAX_FILE_SIZE) {
      setNotice("This file is larger than 10 MB. Choose a smaller CSV.");
      return;
    }

    setIsLoading(true);
    Papa.parse<CsvRow>(file, {
      header: true,
      skipEmptyLines: "greedy",
      worker: true,
      complete: (result) => {
        const nextHeaders = result.meta.fields ?? [];
        if (nextHeaders.length === 0) {
          setNotice("No column headers were found. Check the first row of your CSV.");
          setIsLoading(false);
          return;
        }

        const nextRows = result.data.map((row) =>
          Object.fromEntries(
            nextHeaders.map((header) => [header, String(row[header] ?? "")]),
          ),
        );
        setHeaders(nextHeaders);
        setRows(nextRows);
        setFileName(file.name);
        setQuery("");
        setNotice(
          result.errors.length
            ? `Loaded ${nextRows.length} rows with ${result.errors.length} CSV formatting warning(s).`
            : `Loaded ${nextRows.length} rows successfully.`,
        );
        setIsLoading(false);
      },
      error: (error) => {
        setNotice(`Could not read this CSV: ${error.message}`);
        setIsLoading(false);
      },
    });
  }

  function handleFileChange(event: ChangeEvent<HTMLInputElement>) {
    loadCsv(event.currentTarget.files?.[0]);
  }

  function handleDrop(event: DragEvent<HTMLDivElement>) {
    event.preventDefault();
    setIsDragging(false);
    loadCsv(event.dataTransfer.files[0]);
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

  function clearCsv() {
    setFileName("");
    setHeaders([]);
    setRows([]);
    setQuery("");
    setNotice("");
    if (fileInput.current) {
      fileInput.current.value = "";
    }
  }

  return (
    <div className="dashboard-shell">
      <aside className="dashboard-sidebar">
        <Link
          className="brand dashboard-brand"
          href="/dashboard"
          aria-label="CampnAI dashboard"
        >
          <BrandMark />
          <span className="brand-name">CampnAI</span>
        </Link>
        <p className="sidebar-label">WORKSPACE</p>
        <a className="sidebar-link active" href="#upload-search" aria-current="page">
          <GridIcon />
          <span>Upload &amp; Search</span>
        </a>
        <div className="sidebar-bottom">
          <div className="user-chip">
            <span className="user-avatar" aria-hidden="true">
              {email.charAt(0).toUpperCase()}
            </span>
            <span className="user-email">{email}</span>
          </div>
          <button
            className="signout-button"
            type="button"
            onClick={signOut}
            disabled={isSigningOut}
          >
            <SignOutIcon />
            {isSigningOut ? "Signing out…" : "Sign out"}
          </button>
        </div>
      </aside>

      <main className="dashboard-main" id="upload-search">
        <header className="dashboard-topbar">
          <div className="breadcrumbs">
            <span>Workspace</span>
            <span aria-hidden="true">/</span>
            <strong>Upload &amp; Search</strong>
          </div>
          <div className="secure-badge">
            <LockIcon />
            <span>Private to this browser</span>
          </div>
        </header>

        <section className="dashboard-content">
          <div className="dashboard-heading">
            <div>
              <p className="dashboard-eyebrow">TEAM WORKSPACE</p>
              <h1>Upload &amp; Search</h1>
              <p className="dashboard-subtitle">
                Add a CSV and quickly find the campaign data you need.
              </p>
            </div>
          </div>

          <div className="stats-grid" aria-label="CSV summary">
            <div className="stat-card">
              <span className="stat-icon blue-icon"><RowsIcon /></span>
              <div>
                <span className="stat-label">Total rows</span>
                <strong>{rows.length.toLocaleString()}</strong>
              </div>
            </div>
            <div className="stat-card">
              <span className="stat-icon purple-icon"><ColumnsIcon /></span>
              <div>
                <span className="stat-label">Columns</span>
                <strong>{headers.length.toLocaleString()}</strong>
              </div>
            </div>
            <div className="stat-card file-stat">
              <span className="stat-icon green-icon"><FileIcon /></span>
              <div className="file-stat-copy">
                <span className="stat-label">Current file</span>
                <strong title={fileName}>{fileName || "No file uploaded"}</strong>
              </div>
            </div>
          </div>

          <section className="workspace-card upload-card" aria-labelledby="upload-title">
            <div className="section-heading">
              <div>
                <h2 id="upload-title">Your campaign data here</h2>
                <p>Upload a CSV file to make its rows searchable.</p>
              </div>
              {fileName && (
                <button className="clear-button" type="button" onClick={clearCsv}>
                  Clear file
                </button>
              )}
            </div>

            <div
              className={`drop-zone${isDragging ? " is-dragging" : ""}`}
              onDragEnter={(event) => {
                event.preventDefault();
                setIsDragging(true);
              }}
              onDragOver={(event) => event.preventDefault()}
              onDragLeave={(event) => {
                if (!event.currentTarget.contains(event.relatedTarget as Node | null)) {
                  setIsDragging(false);
                }
              }}
              onDrop={handleDrop}
            >
              <input
                ref={fileInput}
                className="visually-hidden"
                id="csv-file"
                type="file"
                accept=".csv,text/csv"
                onChange={handleFileChange}
              />
              <span className="upload-icon"><UploadIcon /></span>
              <p className="drop-title">
                {isLoading ? "Reading your file…" : "Drop your CSV file here"}
              </p>
              <p className="drop-hint">or choose a file from your computer · Up to 10 MB</p>
              <label className="browse-button" htmlFor="csv-file">
                {fileName ? "Choose another file" : "Choose CSV file"}
              </label>
            </div>
            <p className="privacy-note">
              <LockIcon />
              Your file is processed in this browser and is not uploaded to a server.
            </p>
            {notice && (
              <p className="csv-notice" role="status" aria-live="polite">
                {notice}
              </p>
            )}
          </section>

          <section className="workspace-card results-card" aria-labelledby="results-title">
            <div className="section-heading results-heading">
              <div>
                <h2 id="results-title">Search your data</h2>
                <p>
                  {rows.length
                    ? `${filteredRows.length.toLocaleString()} of ${rows.length.toLocaleString()} rows`
                    : "Upload a CSV to start searching"}
                </p>
              </div>
              <label className="search-box">
                <SearchIcon />
                <input
                  type="search"
                  placeholder="Search any column..."
                  aria-label="Search all CSV columns"
                  value={query}
                  onChange={(event) => setQuery(event.currentTarget.value)}
                  disabled={rows.length === 0}
                />
                {query && (
                  <button
                    type="button"
                    className="clear-search"
                    aria-label="Clear search"
                    onClick={() => setQuery("")}
                  >
                    ×
                  </button>
                )}
              </label>
            </div>

            {headers.length > 0 ? (
              filteredRows.length > 0 ? (
                <>
                  <div className="table-scroll">
                    <table className="data-table">
                      <thead>
                        <tr>
                          <th className="row-number">#</th>
                          {headers.map((header) => <th key={header}>{header}</th>)}
                        </tr>
                      </thead>
                      <tbody>
                        {filteredRows.slice(0, MAX_PREVIEW_ROWS).map((row, rowIndex) => (
                          <tr key={rowIndex}>
                            <td className="row-number">{rowIndex + 1}</td>
                            {headers.map((header) => (
                              <td key={header} title={row[header]}>
                                {row[header] || "—"}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                  {filteredRows.length > MAX_PREVIEW_ROWS && (
                    <p className="table-footnote">
                      Showing the first {MAX_PREVIEW_ROWS} matches. Refine your search to narrow the results.
                    </p>
                  )}
                </>
              ) : (
                <div className="empty-results">
                  <SearchIcon />
                  <strong>No matching rows</strong>
                  <span>Try a different search term.</span>
                </div>
              )
            ) : (
              <div className="empty-results">
                <RowsIcon />
                <strong>Your CSV preview will appear here</strong>
                <span>Upload a file above, then search across every column.</span>
              </div>
            )}
          </section>
          <p className="dashboard-footnote">
            CSV data is kept only in this browser session. Refreshing or closing this page clears the data.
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

function SearchIcon() {
  return (
    <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <circle cx="8.8" cy="8.8" r="5.6" stroke="currentColor" strokeWidth="1.6" />
      <path d="m13 13 3.7 3.7" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" />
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

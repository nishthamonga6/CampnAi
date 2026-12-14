"use client";

import Papa from "papaparse";
import Link from "next/link";
import ReactMarkdown from "react-markdown";
import remarkGfm from "remark-gfm";
import { useRouter } from "next/navigation";
import {
  useMemo,
  useRef,
  useState,
  type ChangeEvent,
  type DragEvent,
  type FormEvent,
} from "react";
import { buildCsvContext, type CsvRow } from "@/lib/csv-context";

type AIProvider = "openai" | "anthropic" | "gemini" | null;
type ChatMessage = {
  role: "user" | "assistant";
  content: string;
};

const MAX_FILE_SIZE = 10 * 1024 * 1024;
const MAX_PREVIEW_ROWS = 100;

export default function DashboardClient({
  email,
  aiProvider,
}: {
  email: string;
  aiProvider: AIProvider;
}) {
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
  const [chatMessages, setChatMessages] = useState<ChatMessage[]>([]);
  const [chatInput, setChatInput] = useState("");
  const [chatError, setChatError] = useState("");
  const [failedQuestion, setFailedQuestion] = useState("");
  const [isSendingChat, setIsSendingChat] = useState(false);

  const providerLabel =
    aiProvider === "anthropic"
      ? "Claude API"
      : aiProvider === "openai"
        ? "OpenAI API"
        : aiProvider === "gemini"
          ? "Google Gemini API"
          : "AI provider needs setup";
  const providerName =
    aiProvider === "anthropic"
      ? "Claude"
      : aiProvider === "openai"
        ? "OpenAI"
        : aiProvider === "gemini"
          ? "Google Gemini"
          : "your configured AI provider";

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
        setChatMessages([]);
        setChatError("");
        setFailedQuestion("");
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
    setChatMessages([]);
    setChatError("");
    setFailedQuestion("");
    if (fileInput.current) {
      fileInput.current.value = "";
    }
  }

  async function askAssistant(question: string) {
    const trimmedQuestion = question.trim();
    if (!trimmedQuestion || isSendingChat) {
      return;
    }

    const previousMessages = chatMessages.slice(-6);
    const userMessage: ChatMessage = { role: "user", content: trimmedQuestion };
    setChatMessages((current) => [...current, userMessage]);
    setChatInput("");
    setChatError("");
    setFailedQuestion("");
    setIsSendingChat(true);

    function showChatError(message: string) {
      setChatMessages((current) => {
        const lastMessage = current.at(-1);
        return lastMessage?.role === "user" &&
          lastMessage.content === trimmedQuestion
          ? current.slice(0, -1)
          : current;
      });
      setChatError(message);
      setChatInput(trimmedQuestion);
      setFailedQuestion(trimmedQuestion);
    }

    try {
      const response = await fetch("/api/ai/chat", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          question: trimmedQuestion,
          history: previousMessages,
          context: rows.length
            ? buildCsvContext(headers, rows, trimmedQuestion)
            : null,
        }),
      });
      let result: { answer?: string; error?: string };
      try {
        result = (await response.json()) as {
          answer?: string;
          error?: string;
        };
      } catch {
        showChatError("The AI service returned an unreadable response. Try again.");
        return;
      }

      if (!response.ok) {
        showChatError(result.error ?? "The AI assistant could not answer. Try again.");
        return;
      }

      const answer = result.answer;
      if (!answer) {
        showChatError("The AI provider returned an empty answer. Try again.");
        return;
      }

      setChatMessages((current) => [
        ...current,
        { role: "assistant", content: answer },
      ]);
    } catch {
      showChatError("Could not reach the AI assistant. Check your connection and try again.");
    } finally {
      setIsSendingChat(false);
    }
  }

  function handleChatSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    void askAssistant(chatInput);
  }

  return (
    <div className="dashboard-shell">
      <aside className="dashboard-sidebar">
        <Link
          className="brand dashboard-brand"
          href="/dashboard"
          aria-label="CampnAi dashboard"
        >
          <BrandMark />
          <span className="brand-name">CampnAi</span>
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
            <span>AI context sent only when you ask</span>
          </div>
        </header>

        <section className="dashboard-content">
          <div className="dashboard-heading">
            <div>
              <p className="dashboard-eyebrow">TEAM WORKSPACE</p>
              <h1>Upload &amp; Search</h1>
              <p className="dashboard-subtitle">
                Add a CSV and quickly find the CampnAi data you need.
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
                <h2 id="upload-title">Your CampnAi data here</h2>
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
              Your full CSV stays in this browser. Chat sends a summary and selected rows to the AI provider.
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
          <section className="workspace-card ai-assistant" aria-labelledby="assistant-title">
            <div className="section-heading assistant-heading">
              <div>
                <h2 id="assistant-title">Ask CampnAi</h2>
                <p>Ask anything, or get answers grounded in your campaign data.</p>
              </div>
              <span className={`provider-badge${aiProvider ? " is-configured" : ""}`}>
                <SparkleIcon />
                {providerLabel}
              </span>
            </div>

            <p className="ai-disclosure">
              <LockIcon />
              {rows.length
                ? `Your question, recent chat, column summaries, and up to 40 relevant or sample rows are sent to ${providerName} when you ask.`
                : `Your question and recent chat are sent to ${providerName} when you ask. Upload a CSV to include its context.`}{" "}
              Avoid personal or sensitive data.
            </p>

            <div className="chat-messages" role="log" aria-live="polite" aria-label="AI chat">
              {chatMessages.length === 0 ? (
                <div className="chat-welcome">
                  <span className="assistant-avatar"><SparkleIcon /></span>
                  <div>
                    <strong>What would you like to know?</strong>
                    <p>Ask a general question or upload a CSV for data-specific answers.</p>
                  </div>
                </div>
              ) : (
                chatMessages.map((message, index) => (
                  <article
                    className={`chat-message ${message.role === "user" ? "from-user" : "from-assistant"}`}
                    key={`${message.role}-${index}`}
                  >
                    <span className="chat-message-label">
                      {message.role === "user" ? "You" : "CampnAi assistant"}
                    </span>
                    {message.role === "assistant" ? (
                      <div className="chat-markdown">
                        <ReactMarkdown remarkPlugins={[remarkGfm]}>
                          {message.content}
                        </ReactMarkdown>
                      </div>
                    ) : (
                      <p>{message.content}</p>
                    )}
                  </article>
                ))
              )}
              {isSendingChat && <p className="chat-thinking" role="status">Thinking…</p>}
            </div>

            {chatError && (
              <div className="chat-error-row">
                <p className="chat-error" role="alert" aria-live="assertive">
                  {chatError}
                </p>
                {failedQuestion && (
                  <button
                    className="chat-retry-button"
                    type="button"
                    disabled={isSendingChat}
                    onClick={() => void askAssistant(failedQuestion)}
                  >
                    Retry
                  </button>
                )}
              </div>
            )}

            <div className="chat-suggestions" aria-label="Suggested questions">
              {rows.length ? (
                <>
                  <button
                    type="button"
                    disabled={isSendingChat}
                    onClick={() => void askAssistant("Summarize the main patterns and useful takeaways in this campaign dataset.")}
                  >
                    Summarize this data
                  </button>
                  <button
                    type="button"
                    disabled={isSendingChat}
                    onClick={() => void askAssistant("Recommend three practical next steps based on the strongest and weakest signals in this campaign dataset.")}
                  >
                    Get AI recommendations
                  </button>
                  <button
                    type="button"
                    disabled={isSendingChat}
                    onClick={() => void askAssistant("Which records or segments appear to perform best, and what evidence supports that?")}
                  >
                    Find top performers
                  </button>
                </>
              ) : (
                <>
                  <button
                    type="button"
                    disabled={isSendingChat}
                    onClick={() => void askAssistant("Explain return on ad spend in simple terms.")}
                  >
                    Explain a marketing metric
                  </button>
                  <button
                    type="button"
                    disabled={isSendingChat}
                    onClick={() => void askAssistant("Brainstorm three creative campaign ideas for a new product launch.")}
                  >
                    Brainstorm campaign ideas
                  </button>
                  <button
                    type="button"
                    disabled={isSendingChat}
                    onClick={() => void askAssistant("Help me write a concise campaign brief template.")}
                  >
                    Draft a campaign brief
                  </button>
                </>
              )}
            </div>

            <form className="chat-form" onSubmit={handleChatSubmit}>
              <textarea
                value={chatInput}
                onChange={(event) => setChatInput(event.currentTarget.value)}
                placeholder={rows.length ? "Ask anything about this CSV or another topic…" : "Ask CampnAi anything…"}
                aria-label="Ask CampnAi"
                maxLength={1200}
                rows={2}
                disabled={isSendingChat}
              />
              <button
                className="chat-send-button"
                type="submit"
                disabled={!chatInput.trim() || isSendingChat}
                aria-label="Send message"
              >
                {isSendingChat ? "Thinking…" : "Ask"}
                {!isSendingChat && <SendIcon />}
              </button>
            </form>
            <p className="ai-cost-note">
              AI replies use your configured provider API and may incur charges.
            </p>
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

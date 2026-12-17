"use client";

import ReactMarkdown, { type Components } from "react-markdown";
import remarkGfm from "remark-gfm";
import { useEffect, useRef, useState, type FormEvent, type ReactNode } from "react";
import { buildCsvContext } from "@/lib/csv-context";
import { buildSheetView } from "@/lib/workbook/display";
import { detectHeaderRow, usedRange } from "@/lib/workbook/model";
import { OperationError, type RecordedOperation } from "@/lib/workbook/operations";
import { isDatabaseNotConfigured, RemoteUnavailableError, type ChatTurn, type WorkbookStore } from "@/lib/workbook/store";
import type { Sheet, Workbook } from "@/lib/workbook/types";
import { gzipJson, prepareImage, readSpreadsheetFile } from "./workbook-io";

type AIProvider = "openai" | "anthropic" | "gemini" | null;

type ChatEntry = {
  role: "user" | "assistant";
  content: string;
  changes?: string[];
  status?: "applied" | "preview" | "failed" | "undone" | "none";
  /** The workbook right after these changes, so Undo is offered only while nothing else changed. */
  after?: Workbook;
};

type Attachment =
  | { kind: "sheet"; name: string; sheet: Sheet }
  | { kind: "image"; name: string; mediaType: string; data: string };

const MAX_REFERENCE_ROWS = 60;

function trimReference(sheet: Sheet): Sheet {
  const cells: Sheet["cells"] = {};
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const row = Number(/\d+$/.exec(key)?.[0] ?? 0);
    if (row <= MAX_REFERENCE_ROWS) cells[key] = cell;
  }
  return { ...sheet, cells };
}

/** Chat entries as stored: without the workbook copies kept for Undo. */
function toTurns(entries: ChatEntry[]): ChatTurn[] {
  return entries.map((entry) => ({ role: entry.role, content: entry.content, changes: entry.changes, status: entry.status }));
}

/** Last completed user/assistant pairs, within the server's history limits. */
function historyFor(entries: ChatEntry[]) {
  const pairs: Array<{ role: "user" | "assistant"; content: string }> = [];
  for (let i = 0; i + 1 < entries.length; i++) {
    const user = entries[i];
    const assistant = entries[i + 1];
    if (user.role !== "user" || assistant.role !== "assistant") continue;
    const changeNote = assistant.changes?.length
      ? `\n\n[Changes ${assistant.status === "applied" ? "applied" : assistant.status === "undone" ? "applied, then undone by the user" : assistant.status === "preview" ? "awaiting the user's confirmation" : "not applied"}: ${assistant.changes.join("; ")}]`
      : "";
    pairs.push({ role: "user", content: user.content.slice(0, 1200) }, { role: "assistant", content: `${assistant.content}${changeNote}`.slice(0, 12_000) });
    i++;
  }
  return pairs.slice(-6);
}

/**
 * Tables scroll sideways in their own box, and each cell's text is capped at a
 * readable width so short values stay on one line and long notes wrap neatly.
 */
// react-markdown passes its syntax-tree node as a prop; it must not reach the DOM.
function withoutNode<T extends { node?: unknown }>(props: T): Omit<T, "node"> {
  const rest = { ...props };
  delete rest.node;
  return rest;
}

const MARKDOWN_COMPONENTS: Components = {
  table: (props) => (
    <div className="chat-table-scroll">
      <table {...withoutNode(props)} />
    </div>
  ),
  th: ({ children, ...props }) => (
    <th {...withoutNode(props)}>
      <span className="chat-cell">{children}</span>
    </th>
  ),
  td: ({ children, ...props }) => (
    <td {...withoutNode(props)}>
      <span className="chat-cell">{children}</span>
    </td>
  ),
};

/** Just past the store's one-minute pause after a failed request, so the retry really reaches the server. */
const HISTORY_RETRY_MS = 65_000;

function PaperclipIcon() {
  return (
    <svg viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path d="m20.5 11.5-8.1 8.1a5 5 0 0 1-7.1-7.1l8.5-8.5a3.3 3.3 0 0 1 4.7 4.7l-8.5 8.5a1.7 1.7 0 0 1-2.4-2.4l7.8-7.8" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

export function AssistantPanel({
  aiProvider,
  workbook,
  sheet,
  selectionRange,
  previewPending,
  store,
  onSendingChange,
  applyConfirmed,
  undo,
  exportFile,
  icons,
}: {
  aiProvider: AIProvider;
  workbook: Workbook;
  sheet: Sheet;
  selectionRange: string;
  previewPending: boolean;
  store: WorkbookStore;
  onSendingChange: (sending: boolean) => void;
  applyConfirmed: (operations: RecordedOperation[], now: string) => Workbook | null;
  undo: (steps?: number) => number;
  exportFile: (format: "xlsx" | "csv", sheetId?: string) => Promise<void>;
  icons: { sparkle: ReactNode; send: ReactNode; lock: ReactNode };
}) {
  const [entries, setEntries] = useState<ChatEntry[]>([]);
  const [input, setInput] = useState("");
  const [error, setError] = useState("");
  // offline: the server was briefly unreachable (retried); unconfigured: no database on this server.
  const [historyIssue, setHistoryIssue] = useState<{ kind: "offline" | "unconfigured" | "error"; message: string } | null>(null);
  const [historyRetryTick, setHistoryRetryTick] = useState(0);
  const [failedQuestion, setFailedQuestion] = useState("");
  const [sending, setSending] = useState(false);
  const [attachment, setAttachment] = useState<Attachment | null>(null);
  const [attaching, setAttaching] = useState(false);
  const fileInput = useRef<HTMLInputElement>(null);
  const logRef = useRef<HTMLDivElement>(null);
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  // The message box grows with its text, up to a few lines, then scrolls.
  useEffect(() => {
    const box = textareaRef.current;
    if (!box) return;
    box.style.height = "auto";
    box.style.height = `${Math.min(box.scrollHeight, 160)}px`;
  }, [input]);
  const chatLoaded = useRef(true);
  const historySaveTimer = useRef<ReturnType<typeof setTimeout> | null>(null);
  const supportsWorkbookTools = aiProvider !== null;
  const hasData = !!usedRange(sheet);

  // Every visit starts with a new, empty chat. The save effect below runs once on load
  // with no messages, which also clears the conversation stored from earlier visits.

  useEffect(() => {
    if (!chatLoaded.current) return;
    if (historySaveTimer.current) clearTimeout(historySaveTimer.current);
    let retryTimer: ReturnType<typeof setTimeout> | null = null;
    historySaveTimer.current = setTimeout(() => {
      // saveChat keeps a copy in this browser first, then syncs it to the server.
      store
        .saveChat(toTurns(entries))
        .then(() => setHistoryIssue(null))
        .catch((error: unknown) => {
          const message = error instanceof Error ? error.message : "AI history could not be saved.";
          if (isDatabaseNotConfigured(message)) {
            setHistoryIssue({ kind: "unconfigured", message });
          } else if (error instanceof RemoteUnavailableError) {
            // A passing network problem: try again shortly instead of giving up for the visit.
            setHistoryIssue({ kind: "offline", message });
            retryTimer = setTimeout(() => setHistoryRetryTick((tick) => tick + 1), HISTORY_RETRY_MS);
          } else {
            setHistoryIssue({ kind: "error", message });
          }
        });
    }, 250);
    return () => {
      if (historySaveTimer.current) clearTimeout(historySaveTimer.current);
      if (retryTimer) clearTimeout(retryTimer);
    };
  }, [entries, historyRetryTick, store]);

  useEffect(() => {
    logRef.current?.scrollTo({ top: logRef.current.scrollHeight, behavior: "smooth" });
  }, [entries, sending]);

  async function attach(file: File | undefined) {
    if (!file) return;
    setError("");
    setAttaching(true);
    try {
      if (file.type.startsWith("image/")) {
        const image = await prepareImage(file);
        setAttachment({ kind: "image", ...image });
      } else {
        const sheets = await readSpreadsheetFile(file);
        setAttachment({ kind: "sheet", name: file.name, sheet: trimReference(sheets[0]) });
      }
    } catch (e) {
      setError(e instanceof Error ? e.message : "Could not read this file.");
    } finally {
      setAttaching(false);
    }
  }

  async function askLegacy(question: string, history: ReturnType<typeof historyFor>) {
    let context = null;
    const used = usedRange(sheet);
    if (used) {
      const view = buildSheetView(workbook, sheet);
      const headerRow = detectHeaderRow(sheet);
      const headers: string[] = [];
      for (let col = 0; col <= used.c2; col++) headers.push(view.display(headerRow - 1, col).text || `Column ${col + 1}`);
      const rows = [];
      for (let row = headerRow; row <= used.r2; row++) {
        rows.push(Object.fromEntries(headers.map((h, col) => [h, view.display(row, col).text])));
      }
      context = buildCsvContext(headers, rows, question);
    }
    const response = await fetch("/api/ai/chat", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ question: question.slice(0, 1200), history, context }),
    });
    const result = (await response.json().catch(() => ({}))) as { answer?: string; error?: string };
    if (!response.ok || !result.answer) throw new Error(result.error ?? "The AI assistant could not answer. Try again.");
    return result.answer;
  }

  function undoEntry(index: number) {
    if (!undo(1)) return;
    setEntries((current) => current.map((entry, i) => (i === index ? { ...entry, status: "undone", after: undefined } : entry)));
  }

  function newChat() {
    if (sending) return;
    setEntries([]);
    setInput("");
    setError("");
    setFailedQuestion("");
    setAttachment(null);
  }

  async function ask(question: string) {
    const trimmed = question.trim();
    if (!trimmed || sending) return;
    if (!chatLoaded.current) {
      setError("Loading your conversation history. Please try again in a moment.");
      return;
    }
    if (previewPending) {
      setError("Apply or discard the previewed changes before asking for more.");
      return;
    }
    const history = historyFor(entries);
    const sentAttachment = attachment;
    setEntries((current) => [...current, { role: "user", content: sentAttachment ? `${trimmed}\n\n📎 ${sentAttachment.name}` : trimmed }]);
    setInput("");
    setError("");
    setFailedQuestion("");
    setSending(true);
    onSendingChange(true);

    const fail = (message: string) => {
      setEntries((current) => {
        const last = current.at(-1);
        return last?.role === "user" ? current.slice(0, -1) : current;
      });
      setError(message);
      setInput(trimmed);
      setFailedQuestion(trimmed);
    };

    try {
      if (!supportsWorkbookTools) {
        const answer = await askLegacy(trimmed, history);
        setEntries((current) => [...current, { role: "assistant", content: answer }]);
        return;
      }
      const body = await gzipJson({
        question: trimmed,
        history,
        workbook,
        selection: { sheetId: sheet.id, range: selectionRange },
        reference: sentAttachment?.kind === "sheet" ? sentAttachment.sheet : null,
        image: sentAttachment?.kind === "image" ? { mediaType: sentAttachment.mediaType, data: sentAttachment.data, name: sentAttachment.name } : null,
        today: new Date().toLocaleDateString("en-CA"),
      });
      const response = await fetch("/api/ai/assistant", {
        method: "POST",
        headers: { "Content-Type": "application/octet-stream", "X-Body-Encoding": "gzip" },
        body,
      });
      let result: { answer?: string; error?: string; operations?: RecordedOperation[]; now?: string };
      try {
        result = await response.json();
      } catch {
        fail("The AI service returned an unreadable response. Try again.");
        return;
      }
      if (!response.ok) {
        fail(result.error ?? "The AI assistant could not answer. Try again.");
        return;
      }

      const operations = result.operations ?? [];
      const changes: string[] = [];
      let status: ChatEntry["status"] = "none";
      let after: Workbook | undefined;
      const changing = operations.filter((op) => !op.clientAction);
      if (changing.length) {
        try {
          after = applyConfirmed(changing, result.now ?? new Date().toISOString()) ?? undefined;
          status = "applied";
          changes.push(...changing.map((op) => op.summary));
        } catch (e) {
          status = "failed";
          changes.push(`The changes could not be applied in your browser: ${e instanceof OperationError ? e.message : "unexpected error"}. Nothing was changed.`);
        }
      }
      for (const op of operations) {
        if (op.clientAction?.type === "undo") {
          const undone = undo(op.clientAction.steps);
          changes.push(undone ? `Undid the last ${undone === 1 ? "change" : `${undone} changes`}.` : "There was nothing to undo.");
          status = undone ? "applied" : status;
        } else if (op.clientAction?.type === "export") {
          try {
            await exportFile(op.clientAction.format, op.clientAction.sheetId);
            changes.push(op.clientAction.format === "xlsx" ? "Downloaded the workbook as Excel (.xlsx)." : "Downloaded the sheet as CSV (raw values only).");
          } catch {
            changes.push("The download could not be created.");
          }
        }
      }
      setEntries((current) => [...current, { role: "assistant", content: result.answer ?? "", changes, status, after }]);
      setAttachment(null);
    } catch (e) {
      fail(e instanceof Error && !supportsWorkbookTools ? e.message : "Could not reach the AI assistant. Check your connection and try again.");
    } finally {
      setSending(false);
      onSendingChange(false);
    }
  }

  function submit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    void ask(input);
  }

  const suggestions = hasData
    ? [
        ["Make this sheet look professional", "Make this sheet look professional: clear header, sensible number and date formats, borders, alternating rows, fitted columns and a frozen header."],
        ["Highlight pending rows", "Highlight rows where the status is pending in yellow and completed in green."],
        ["Summarize this data", "Summarize the main patterns and useful takeaways in this sheet."],
        ["Clean up the data", "Clean this sheet: trim spaces, remove duplicate rows and format phone numbers consistently. Tell me what you changed."],
      ]
    : [
        ["Create a client tracker", "Create a professional client tracker sheet with columns for client, contact, phone, email, status (dropdown: Pending, In progress, Completed), amount and due date."],
        ["Explain a marketing metric", "Explain return on ad spend in simple terms."],
        ["Draft a project brief", "Help me write a concise project brief template."],
      ];

  return (
    <section className="workspace-card ai-assistant" aria-labelledby="assistant-title">
      <div className="section-heading assistant-heading">
        <div>
          <h2 id="assistant-title">Ask CampnAi</h2>
          <p>{supportsWorkbookTools ? "Ask anything, or tell it what to do with your sheets." : "Ask anything, or get answers grounded in your sheet."}</p>
        </div>
        <button
          type="button"
          className="new-chat-button"
          onClick={newChat}
          disabled={sending || (!entries.length && !error && !attachment)}
          title="Clear this conversation and start a new chat"
        >
          + New chat
        </button>
        <span className={`provider-badge${aiProvider ? " is-configured" : ""}`}>
          {icons.sparkle}
          {aiProvider === "anthropic" ? "Claude API" : aiProvider === "openai" ? "OpenAI API" : aiProvider === "gemini" ? "Google Gemini API" : "AI provider needs setup"}
        </span>
      </div>


      {historyIssue?.kind === "unconfigured" && (
        <p className="chat-offline-note">Chat history is kept in this browser only while the database isn&apos;t connected.</p>
      )}
      {historyIssue?.kind === "offline" && (
        <p className="chat-offline-note">Chat history is saved in this browser and will sync again when the connection is back.</p>
      )}
      {historyIssue?.kind === "error" && (
        <p className="chat-persistence-error" role="alert">
          Conversation history is not synchronized: {historyIssue.message}
        </p>
      )}

      <div className="chat-messages" role="log" aria-live="polite" aria-label="AI chat" ref={logRef}>
        {entries.length === 0 ? (
          <div className="chat-welcome">
            <span className="assistant-avatar">{icons.sparkle}</span>
            <div>
              <strong>What would you like to do?</strong>
              <p>{supportsWorkbookTools ? "Format, clean, analyze or restructure your sheets, attach a reference file or screenshot to copy its format, or ask any question." : "Ask a general question or about your sheet."}</p>
            </div>
          </div>
        ) : (
          entries.map((entry, index) => (
            <article className={`chat-message ${entry.role === "user" ? "from-user" : "from-assistant"}`} key={index}>
              <span className="chat-message-label">{entry.role === "user" ? "You" : "CampnAi assistant"}</span>
              {entry.role === "assistant" ? (
                <>
                  {entry.content && (
                    <div className="chat-markdown">
                      <ReactMarkdown remarkPlugins={[remarkGfm]} components={MARKDOWN_COMPONENTS}>{entry.content}</ReactMarkdown>
                    </div>
                  )}
                  {!!entry.changes?.length && (
                    <div className={`chat-changes status-${entry.status}`}>
                      <strong>
                        {entry.status === "preview"
                          ? "Proposed changes (review them above the sheet)"
                          : entry.status === "failed"
                            ? "Changes not applied"
                            : entry.status === "undone"
                              ? "Changes undone"
                              : entry.status === "applied"
                                ? "Changes applied to the sheet"
                                : "Changes"}
                      </strong>
                      <ul>
                        {entry.changes.map((change, i) => (
                          <li key={i}>{change}</li>
                        ))}
                      </ul>
                      {entry.status === "applied" && entry.after && entry.after === workbook && (
                        <button type="button" className="chat-undo-button" disabled={sending} onClick={() => undoEntry(index)}>
                          Undo these changes
                        </button>
                      )}
                    </div>
                  )}
                </>
              ) : (
                <p>{entry.content}</p>
              )}
            </article>
          ))
        )}
        {sending && (
          <p className="chat-thinking" role="status">
            <span className="chat-typing" aria-hidden="true"><i /><i /><i /></span>
            Working on it…
          </p>
        )}
      </div>

      {error && (
        <div className="chat-error-row">
          <p className="chat-error" role="alert" aria-live="assertive">{error}</p>
          {failedQuestion && (
            <button className="chat-retry-button" type="button" disabled={sending} onClick={() => void ask(failedQuestion)}>
              Retry
            </button>
          )}
        </div>
      )}

      {!entries.length && <div className="chat-suggestions" aria-label="Suggested requests">
        {suggestions.map(([label, prompt]) => (
          <button key={label} type="button" disabled={sending} onClick={() => void ask(prompt)}>
            {label}
          </button>
        ))}
      </div>}

      {attachment && (
        <div className="chat-attachment">
          <span>📎 {attachment.kind === "image" ? "Screenshot" : "Reference sheet"}: {attachment.name}</span>
          <button type="button" aria-label="Remove attachment" onClick={() => setAttachment(null)}>×</button>
        </div>
      )}

      <form className="chat-form" onSubmit={submit}>
        <textarea
          value={input}
          onChange={(e) => setInput(e.currentTarget.value)}
          onKeyDown={(e) => {
            if (e.key === "Enter" && !e.shiftKey) {
              e.preventDefault();
              void ask(input);
            }
          }}
          ref={textareaRef}
          placeholder={supportsWorkbookTools ? "Ask a question or tell CampnAi what to change…" : "Ask CampnAi anything…"}
          aria-label="Ask CampnAi"
          maxLength={supportsWorkbookTools ? 4000 : 1200}
          rows={1}
          disabled={sending}
        />
        <span className="chat-form-hint">
          {supportsWorkbookTools ? `Selected ${selectionRange} · ` : ""}Enter to send
        </span>
        <div className="chat-form-actions">
          {supportsWorkbookTools && (
            <>
              <input
                ref={fileInput}
                className="visually-hidden"
                type="file"
                accept=".csv,.xlsx,.xlsm,image/png,image/jpeg,image/webp,image/gif"
                onChange={(e) => {
                  void attach(e.currentTarget.files?.[0]);
                  e.currentTarget.value = "";
                }}
              />
              <button
                type="button"
                className="chat-attach-button"
                disabled={sending || attaching}
                onClick={() => fileInput.current?.click()}
                title="Attach a reference Excel/CSV file or a screenshot"
                aria-label="Attach a file or screenshot"
              >
                <PaperclipIcon />
                <span>{attaching ? "Reading…" : "Attach"}</span>
              </button>
            </>
          )}
          <button className="chat-send-button" type="submit" disabled={!input.trim() || sending} aria-label="Send message" title="Send">
            {icons.send}
          </button>
        </div>
      </form>
      <p
        className="ai-footnote"
        title={supportsWorkbookTools
          ? "When you ask, your request, recent chat, the workbook and any attachment are sent to the AI provider so it can read and edit your sheets. Avoid personal or sensitive data. Shift+Enter adds a new line. Each visit starts a new chat; use New chat to clear it."
          : "Your question, recent chat, column summaries and sample rows are sent to the AI provider when you ask."}
      >
        {icons.lock}
        <span>Sent to {aiProvider === "gemini" ? "Google Gemini" : aiProvider === "openai" ? "OpenAI" : aiProvider === "anthropic" ? "Claude" : "your AI provider"} when you ask · may incur charges</span>
      </p>
    </section>
  );
}

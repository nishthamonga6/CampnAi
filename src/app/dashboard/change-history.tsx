"use client";

import { useEffect, useState } from "react";
import { fullTime, personName, relativeTime } from "./people";

type Entry = {
  at: string;
  who: string;
  action: string;
  summary: string;
  sheet?: string;
  sheetId?: string;
  file?: string;
  cellsChanged?: number;
  changes?: Array<{ cell: string; before: string; after: string }>;
};

const ACTION_LABELS: Record<string, string> = {
  "edited sheet": "edited",
  "added sheet": "added the sheet",
  "deleted sheet": "deleted the sheet",
  "added file": "added the file",
  "deleted file": "deleted the file",
  "went live": "put live",
  "updated live copy": "updated the live copy of",
};

/** A side panel listing who changed what in the team sheets, with before → after values. */
export function ChangeHistory({
  sheetId,
  sheetName,
  me,
  teamEmail,
  onClose,
  onJump,
}: {
  sheetId?: string;
  sheetName?: string;
  me: string;
  teamEmail: string;
  onClose: () => void;
  /** Select a changed cell in the grid. */
  onJump: (sheetId: string, cell: string) => void;
}) {
  const [scope, setScope] = useState<"sheet" | "all">(sheetId ? "sheet" : "all");
  const [result, setResult] = useState<{ key: string; entries: Entry[]; error: string } | null>(null);
  const key = scope === "sheet" && sheetId ? `sheet:${sheetId}` : "all";

  useEffect(() => {
    let cancelled = false;
    const query = key.startsWith("sheet:") ? `?sheetId=${encodeURIComponent(key.slice(6))}` : "";
    fetch(`/api/activity${query}`, { cache: "no-store" })
      .then(async (response) => {
        const body = (await response.json().catch(() => ({}))) as { entries?: Entry[]; error?: string };
        if (cancelled) return;
        setResult({ key, entries: response.ok ? body.entries ?? [] : [], error: response.ok ? "" : body.error ?? "Could not load the change history." });
      })
      .catch(() => {
        if (!cancelled) setResult({ key, entries: [], error: "Could not load the change history." });
      });
    return () => {
      cancelled = true;
    };
  }, [key]);

  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (event.key === "Escape") onClose();
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [onClose]);

  const loading = !result || result.key !== key;
  const name = (email: string) =>
    email.toLowerCase() === me.toLowerCase() ? "You" : personName(email, { team: email.toLowerCase() === teamEmail });

  return (
    <>
      <div className="history-backdrop" onClick={onClose} aria-hidden="true" />
      <aside className="history-panel" role="dialog" aria-modal="true" aria-labelledby="history-title">
        <header className="history-header">
          <div>
            <h2 id="history-title">Change history</h2>
            <p>Who changed what in the team sheets</p>
          </div>
          <button type="button" className="history-close" onClick={onClose} aria-label="Close change history">
            ×
          </button>
        </header>
        {sheetId && (
          <div className="history-scope" role="group" aria-label="Show changes for">
            <button type="button" aria-pressed={scope === "sheet"} onClick={() => setScope("sheet")}>
              {sheetName ? `“${sheetName}”` : "This sheet"}
            </button>
            <button type="button" aria-pressed={scope === "all"} onClick={() => setScope("all")}>
              All sheets
            </button>
          </div>
        )}
        <div className="history-list">
          {loading ? (
            <p className="history-empty">Loading…</p>
          ) : result.error ? (
            <p className="history-empty">{result.error}</p>
          ) : !result.entries.length ? (
            <p className="history-empty">
              No changes recorded yet. Changes are recorded from now on, with the cells that changed.
            </p>
          ) : (
            result.entries.map((entry, index) => {
              const who = name(entry.who);
              const target = entry.sheet ?? entry.file ?? "";
              const more = (entry.cellsChanged ?? 0) - (entry.changes?.length ?? 0);
              return (
                <article className="history-entry" key={`${entry.at}-${index}`}>
                  <div className="history-entry-head">
                    <span className="history-avatar" aria-hidden="true">{who.charAt(0)}</span>
                    <p>
                      <strong>{who}</strong> {ACTION_LABELS[entry.action] ?? entry.action}{" "}
                      {target && <span className="history-target">{target}</span>}
                      <time dateTime={entry.at} title={fullTime(entry.at)}>{relativeTime(entry.at)}</time>
                    </p>
                  </div>
                  {!!entry.changes?.length && (
                    <table className="history-changes">
                      <thead>
                        <tr>
                          <th scope="col">Cell</th>
                          <th scope="col">Before</th>
                          <th scope="col">After</th>
                        </tr>
                      </thead>
                      <tbody>
                        {entry.changes.map((change) => (
                          <tr key={change.cell}>
                            <td>
                              {entry.sheetId ? (
                                <button
                                  type="button"
                                  className="history-cell-link"
                                  title={`Show ${change.cell} in ${entry.sheet ?? "the sheet"}`}
                                  onClick={() => onJump(entry.sheetId!, change.cell)}
                                >
                                  {change.cell}
                                </button>
                              ) : change.cell}
                            </td>
                            <td className="history-before">{change.before || <em>empty</em>}</td>
                            <td className="history-after">{change.after || <em>empty</em>}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  )}
                  {entry.action === "edited sheet" && !entry.changes?.length && (entry.cellsChanged ?? 0) > 0 && (
                    <p className="history-note">Changed the formatting of {entry.cellsChanged} cell{entry.cellsChanged === 1 ? "" : "s"}.</p>
                  )}
                  {more > 0 && !!entry.changes?.length && (
                    <p className="history-note">and {more.toLocaleString()} more cell{more === 1 ? "" : "s"} (values or formatting)</p>
                  )}
                </article>
              );
            })
          )}
        </div>
      </aside>
    </>
  );
}

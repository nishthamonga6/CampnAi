"use client";

import { useDeferredValue, useMemo, useRef, useState, type ChangeEvent } from "react";
import { colToLetters, parseRange, rangeContains, rangeToA1, toA1, type RangeRef } from "@/lib/workbook/address";
import { buildSheetView } from "@/lib/workbook/display";
import { detectHeaderRow, getCell, usedRange } from "@/lib/workbook/model";
import { findImportDuplicates, hashFileContent } from "@/lib/workbook/import-duplicates";
import { parseDateString, isDateFormat } from "@/lib/workbook/numfmt";
import { OperationError, validateValue, type OperationOutcome } from "@/lib/workbook/operations";
import type { CellValue, Sheet, Workbook, WorkbookFileRecord } from "@/lib/workbook/types";
import { SheetGrid, selectionRange, type GridSelection } from "./sheet-grid";
import { downloadCsv, downloadXlsx, readSpreadsheetFile } from "./workbook-io";
import type { PendingPreview, SaveState } from "./use-workbook";

const NUMBER_FORMATS: Array<{ label: string; value: string }> = [
  { label: "General", value: "general" },
  { label: "Number", value: "number" },
  { label: "Currency ($)", value: "currency" },
  { label: "Currency (₹)", value: "currency_inr" },
  { label: "Percent", value: "percent" },
  { label: "Date", value: "date_short" },
  { label: "Date (ISO)", value: "date" },
  { label: "Text", value: "text" },
];

const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36];

function parseEditValue(raw: string, numFmt: string | undefined): CellValue | string {
  if (raw.startsWith("=")) return raw;
  const trimmed = raw.trim();
  if (trimmed === "") return null;
  if (/^-?(0|[1-9]\d*)(\.\d+)?$/.test(trimmed)) return Number(trimmed);
  if (/^-?\.\d+$/.test(trimmed)) return Number(trimmed);
  if (/^(true|false)$/i.test(trimmed)) return trimmed.toLowerCase() === "true";
  if (numFmt && isDateFormat(numFmt)) {
    const serial = parseDateString(trimmed);
    if (serial !== null) return serial;
  }
  return raw;
}

export function WorkbookPanel({
  workbook,
  sheet,
  preview,
  saveState,
  locked,
  canUndo,
  canRedo,
  selection,
  onSelectionChange,
  apply,
  undo,
  redo,
  confirmPreview,
  discardPreview,
  setActiveSheet,
  addSheets,
  files,
  lastEdit,
  onShowHistory,
  onImportedFile,
  notify,
}: {
  workbook: Workbook;
  sheet: Sheet;
  preview: PendingPreview | null;
  saveState: SaveState;
  locked: boolean;
  canUndo: boolean;
  canRedo: boolean;
  selection: GridSelection;
  onSelectionChange: (selection: GridSelection) => void;
  apply: (tool: string, input: Record<string, unknown>) => OperationOutcome;
  undo: (steps?: number) => number;
  redo: () => void;
  confirmPreview: () => void;
  discardPreview: () => void;
  setActiveSheet: (id: string) => void;
  addSheets: (sheets: Sheet[]) => { notes: string[]; workbook: Workbook | null };
  files: WorkbookFileRecord[];
  /** Who last changed this sheet, already formatted. */
  lastEdit?: { name: string; initial: string; when: string; full: string };
  /** Opens the list of who changed what (team sheets only). */
  onShowHistory?: () => void;
  onImportedFile: (file: File, sheets: Sheet[], workbook: Workbook, notes: string[], contentHash: string) => Promise<void>;
  notify: (message: string) => void;
}) {
  const fileInput = useRef<HTMLInputElement>(null);
  const [query, setQuery] = useState("");
  const [formulaDraft, setFormulaDraft] = useState<string | null>(null);
  const [renaming, setRenaming] = useState<{ id: string; name: string } | null>(null);
  const [busy, setBusy] = useState("");
  const deferredQuery = useDeferredValue(query);

  const readOnly = locked || !!preview;
  const view = useMemo(() => buildSheetView(workbook, sheet), [workbook, sheet]);
  const used = useMemo(() => usedRange(sheet), [sheet]);
  const range = selectionRange(selection);
  const rangeText = rangeToA1(range);
  const activeCell = getCell(sheet, selection.focus.row, selection.focus.col);
  const activeDisplay = view.display(selection.focus.row, selection.focus.col);
  const activeStyle = activeDisplay.style;
  const rawActive = activeCell?.f ?? (activeCell?.v === undefined || activeCell?.v === null ? "" : String(activeCell.v));

  const searchHidden = useMemo(() => {
    const text = deferredQuery.trim().toLowerCase();
    if (!text) return null;
    if (!used) return null;
    const headerRow = detectHeaderRow(sheet);
    const hidden = new Set<number>();
    for (let row = headerRow; row < sheet.rowCount; row++) {
      if (row > used.r2) {
        hidden.add(row);
        continue;
      }
      let match = false;
      for (let col = used.c1; col <= used.c2 && !match; col++) {
        if (view.display(row, col).text.toLowerCase().includes(text)) match = true;
      }
      if (!match) hidden.add(row);
    }
    return hidden;
  }, [deferredQuery, sheet, used, view]);
  const matchCount = searchHidden && used
    ? Math.max(0, used.r2 + 1 - detectHeaderRow(sheet) - [...searchHidden].filter((row) => row <= used.r2).length)
    : null;

  function run(tool: string, input: Record<string, unknown>, quiet = true) {
    try {
      const outcome = apply(tool, { sheet: sheet.id, ...input });
      if (!quiet) notify(outcome.summary);
      return true;
    } catch (error) {
      notify(error instanceof OperationError ? error.message : "That change could not be made.");
      return false;
    }
  }

  function format(style: Record<string, unknown>) {
    run("format_cells", { range: rangeText, style, convert_text_values: true });
  }

  function commitCell(row: number, col: number, raw: string): boolean {
    const numFmt = view.display(row, col).style?.numFmt;
    const value = parseEditValue(raw, numFmt);
    if (!raw.startsWith("=") && value !== null) {
      const rule = sheet.validations.find((r) => {
        const rr = parseRange(r.range, sheet);
        return rr ? rangeContains(rr, row, col) : false;
      });
      const problem = rule ? validateValue(rule, value as CellValue) : null;
      if (rule && problem) {
        notify(rule.strict ? `Not saved: ${problem}` : `Saved with a warning: ${problem}`);
        if (rule.strict) return false;
      }
    }
    return run("set_cell_values", { start_cell: toA1(row, col), values: [[value]] });
  }

  function clearRange(target: RangeRef) {
    run("clear_range", { range: rangeToA1(target), what: "values" });
  }

  function paste(row: number, col: number, rows: string[][]) {
    const values = rows.map((line, i) => line.map((raw, j) => parseEditValue(raw, view.display(row + i, col + j).style?.numFmt)));
    run("set_cell_values", { start_cell: toA1(row, col), values });
  }

  function shortcut(key: string, shift: boolean) {
    if (key === "z" && !shift) {
      if (!readOnly) undo();
      return true;
    }
    if ((key === "z" && shift) || key === "y") {
      if (!readOnly) redo();
      return true;
    }
    if (readOnly) return false;
    if (key === "b") format({ bold: activeStyle?.bold ? null : true });
    else if (key === "i") format({ italic: activeStyle?.italic ? null : true });
    else if (key === "u") format({ underline: activeStyle?.underline ? null : true });
    else return false;
    return true;
  }

  async function handleImport(event: ChangeEvent<HTMLInputElement>) {
    const file = event.currentTarget.files?.[0];
    event.currentTarget.value = "";
    if (!file) return;
    setBusy("Importing…");
    try {
      const sheets = await readSpreadsheetFile(file);
      const contentHash = await hashFileContent(file);
      const duplicateIssues = findImportDuplicates(workbook, [{
        fileName: file.name,
        contentHash,
        sheets,
      }], files);
      if (duplicateIssues.length && !window.confirm(
        `Potential duplicates were found:\n\n${duplicateIssues.map((issue) => `• ${issue}`).join("\n")}\n\nAdd them anyway? Duplicate data will be kept.`,
      )) {
        notify("Import cancelled. No sheets were added.");
        return;
      }
      const result = addSheets(sheets);
      if (!result.workbook) throw new Error("The workbook is still loading.");
      await onImportedFile(file, sheets, result.workbook, result.notes, contentHash);
    } catch (error) {
      notify(error instanceof Error ? error.message : "Could not read this file.");
    } finally {
      setBusy("");
    }
  }

  async function exportFile(kind: "xlsx" | "csv") {
    setBusy("Preparing download…");
    try {
      if (kind === "xlsx") await downloadXlsx(workbook);
      else {
        await downloadCsv(workbook, sheet);
        notify("CSV files keep raw values only. Use Excel (.xlsx) to keep formatting and formulas.");
      }
    } catch {
      notify("The download could not be created. Please try again.");
    } finally {
      setBusy("");
    }
  }

  const toggles: Array<{ key: "bold" | "italic" | "underline" | "wrap"; label: string; text: string }> = [
    { key: "bold", label: "Bold (Ctrl+B)", text: "B" },
    { key: "italic", label: "Italic (Ctrl+I)", text: "I" },
    { key: "underline", label: "Underline (Ctrl+U)", text: "U" },
  ];

  const isMerged = sheet.merges.some((m) => m.startsWith(toA1(range.r1, range.c1)));

  return (
    <section className="workspace-card workbook-card" aria-labelledby="workbook-title">
      <div className="section-heading workbook-heading">
        <div>
          <h2 id="workbook-title">Workbook</h2>
          <p>
            {sheet.name} · {matchCount !== null ? `${matchCount.toLocaleString()} matching rows` : `${Math.max(0, (usedRange(sheet)?.r2 ?? -1) + 1).toLocaleString()} rows`} ·{" "}
            <span className={`save-state save-${saveState}`}>
              {saveState === "saving" ? "Saving…" : saveState === "error" ? "Cloud save failed" : saveState === "local" ? "Saved in this browser only" : "Saved to team workspace"}
            </span>
          </p>
          {(lastEdit || onShowHistory) && (
            <p className="sheet-last-edit">
              {lastEdit && (
                <>
                  <span className="sheet-last-edit-avatar" aria-hidden="true">{lastEdit.initial}</span>
                  <span title={lastEdit.full ? `Updated ${lastEdit.full}` : undefined}>
                    Updated by <strong>{lastEdit.name}</strong>
                    {lastEdit.when && <> · {lastEdit.when}</>}
                  </span>
                </>
              )}
              {onShowHistory && (
                <>
                  {lastEdit && <span aria-hidden="true">·</span>}
                  <button type="button" className="sheet-history-link" onClick={onShowHistory}>
                    {lastEdit ? "See what changed" : "Change history"}
                  </button>
                </>
              )}
            </p>
          )}
        </div>
        <div className="workbook-actions">
          <label className="search-box compact">
            <input
              type="search"
              placeholder="Search rows…"
              aria-label="Search rows in this sheet"
              value={query}
              onChange={(e) => setQuery(e.currentTarget.value)}
            />
          </label>
          <input ref={fileInput} className="visually-hidden" type="file" accept=".csv,.xlsx,.xlsm,text/csv" onChange={handleImport} />
          <button type="button" className="clear-button" disabled={readOnly || !!busy} onClick={() => fileInput.current?.click()}>
            Import CSV / Excel
          </button>
          <button type="button" className="clear-button" disabled={!!busy} onClick={() => void exportFile("xlsx")}>
            Export Excel
          </button>
          <button type="button" className="clear-button" disabled={!!busy} onClick={() => void exportFile("csv")}>
            Export CSV
          </button>
        </div>
      </div>

      {preview && (
        <div className="preview-banner" role="status">
          <div>
            <strong>Previewing AI changes</strong>
            <ul>
              {preview.operations.slice(0, 6).map((op, i) => (
                <li key={i}>{op.summary}</li>
              ))}
              {preview.operations.length > 6 && <li>…and {preview.operations.length - 6} more</li>}
            </ul>
          </div>
          <div className="preview-actions">
            <button type="button" className="browse-button" onClick={confirmPreview}>Apply changes</button>
            <button type="button" className="clear-button" onClick={discardPreview}>Discard</button>
          </div>
        </div>
      )}

      <div className="sheet-toolbar" role="toolbar" aria-label="Formatting">
        <button type="button" title="Undo (Ctrl+Z)" aria-label="Undo" disabled={!canUndo || readOnly} onClick={() => undo()}>↶</button>
        <button type="button" title="Redo (Ctrl+Y)" aria-label="Redo" disabled={!canRedo || readOnly} onClick={redo}>↷</button>
        <span className="toolbar-divider" />
        <select
          aria-label="Font size"
          disabled={readOnly}
          value={activeStyle?.fontSize ?? 11}
          onChange={(e) => format({ fontSize: Number(e.currentTarget.value) })}
        >
          {FONT_SIZES.map((size) => (
            <option key={size} value={size}>{size}</option>
          ))}
        </select>
        {toggles.map((t) => (
          <button
            key={t.key}
            type="button"
            title={t.label}
            aria-label={t.label}
            aria-pressed={!!activeStyle?.[t.key]}
            className={`tb-${t.key}${activeStyle?.[t.key] ? " is-on" : ""}`}
            disabled={readOnly}
            onClick={() => format({ [t.key]: activeStyle?.[t.key] ? null : true })}
          >
            {t.text}
          </button>
        ))}
        <label className="color-tool" title="Text color">
          <span style={{ borderBottomColor: activeStyle?.color ?? "#0c1935" }}>A</span>
          <input type="color" aria-label="Text color" disabled={readOnly} value={activeStyle?.color ?? "#0c1935"} onChange={(e) => format({ color: e.currentTarget.value })} />
        </label>
        <label className="color-tool" title="Fill color">
          <span className="fill-swatch" style={{ background: activeStyle?.fill ?? "#ffffff" }} />
          <input type="color" aria-label="Fill color" disabled={readOnly} value={activeStyle?.fill ?? "#ffffff"} onChange={(e) => format({ fill: e.currentTarget.value })} />
        </label>
        <span className="toolbar-divider" />
        {(["left", "center", "right"] as const).map((align) => (
          <button
            key={align}
            type="button"
            title={`Align ${align}`}
            aria-label={`Align ${align}`}
            className={activeStyle?.hAlign === align ? "is-on" : undefined}
            disabled={readOnly}
            onClick={() => format({ hAlign: activeStyle?.hAlign === align ? null : align })}
          >
            {align === "left" ? "⟸" : align === "center" ? "≡" : "⟹"}
          </button>
        ))}
        <button type="button" title="Wrap text" className={activeStyle?.wrap ? "is-on" : undefined} disabled={readOnly} onClick={() => format({ wrap: activeStyle?.wrap ? null : true })}>
          Wrap
        </button>
        <select aria-label="Number format" disabled={readOnly} value="" onChange={(e) => e.currentTarget.value && format({ numFmt: e.currentTarget.value })}>
          <option value="">Format…</option>
          {NUMBER_FORMATS.map((f) => (
            <option key={f.value} value={f.value}>{f.label}</option>
          ))}
        </select>
        <span className="toolbar-divider" />
        <button type="button" title="Add borders" disabled={readOnly} onClick={() => run("format_cells", { range: rangeText, style: {}, border: { sides: "all", style: "thin", color: "#BFBFBF" } })}>
          Borders
        </button>
        <button
          type="button"
          title={isMerged ? "Unmerge cells" : "Merge cells"}
          disabled={readOnly}
          onClick={() => run(isMerged ? "unmerge_cells" : "merge_cells", { range: rangeText }, false)}
        >
          {isMerged ? "Unmerge" : "Merge"}
        </button>
        <button
          type="button"
          title="Freeze the header row"
          className={sheet.freeze.rows ? "is-on" : undefined}
          disabled={readOnly}
          onClick={() => run("freeze_panes", { rows: sheet.freeze.rows ? 0 : detectHeaderRow(sheet), cols: sheet.freeze.cols })}
        >
          Freeze
        </button>
        <button type="button" title="Fit columns to content" disabled={readOnly} onClick={() => run("resize_columns", { columns: "all" }, false)}>
          Fit columns
        </button>
        <button type="button" title="Clear formatting" disabled={readOnly} onClick={() => run("apply_cell_style", { range: rangeText, preset: "clear" })}>
          Clear format
        </button>
      </div>

      <div className="formula-bar">
        <span className="formula-address">{rangeText}</span>
        <span className="formula-fx" aria-hidden="true">fx</span>
        <input
          aria-label="Cell contents"
          value={formulaDraft ?? rawActive}
          disabled={readOnly}
          onFocus={() => setFormulaDraft(rawActive)}
          onChange={(e) => setFormulaDraft(e.currentTarget.value)}
          onBlur={() => setFormulaDraft(null)}
          onKeyDown={(e) => {
            if (e.key === "Enter" && formulaDraft !== null) {
              if (commitCell(selection.focus.row, selection.focus.col, formulaDraft)) {
                setFormulaDraft(null);
                (e.currentTarget as HTMLInputElement).blur();
              }
            } else if (e.key === "Escape") {
              setFormulaDraft(null);
              (e.currentTarget as HTMLInputElement).blur();
            }
          }}
        />
      </div>

      <SheetGrid
        sheet={sheet}
        view={view}
        selection={selection}
        onSelectionChange={onSelectionChange}
        onCommitEdit={commitCell}
        onClear={clearRange}
        onPaste={paste}
        onResizeColumn={(col, width) => run("resize_columns", { columns: colToLetters(col), width })}
        onShortcut={shortcut}
        readOnly={readOnly}
        extraHiddenRows={searchHidden}
      />

      <div className="sheet-tabs" role="tablist" aria-label="Sheets">
        {workbook.sheets.map((s) =>
          renaming?.id === s.id ? (
            <input
              key={s.id}
              autoFocus
              className="sheet-tab-input"
              value={renaming.name}
              aria-label="Sheet name"
              onChange={(e) => setRenaming({ id: s.id, name: e.currentTarget.value })}
              onKeyDown={(e) => {
                if (e.key === "Enter") {
                  if (run("rename_sheet", { sheet: s.id, new_name: renaming.name })) setRenaming(null);
                } else if (e.key === "Escape") setRenaming(null);
              }}
              onBlur={() => setRenaming(null)}
            />
          ) : (
            <button
              key={s.id}
              type="button"
              role="tab"
              aria-selected={s.id === sheet.id}
              className={`sheet-tab${s.id === sheet.id ? " is-active" : ""}`}
              onClick={() => setActiveSheet(s.id)}
              onDoubleClick={() => !readOnly && setRenaming({ id: s.id, name: s.name })}
              title="Double-click to rename"
            >
              {s.name}
            </button>
          ),
        )}
        <button type="button" className="sheet-tab add" aria-label="Add sheet" disabled={readOnly} onClick={() => run("create_sheet", {}, false)}>
          +
        </button>
        <span className="sheet-tab-tools">
          <button type="button" disabled={readOnly} onClick={() => run("duplicate_sheet", {}, false)}>Duplicate</button>
          <button
            type="button"
            disabled={readOnly || workbook.sheets.length < 2}
            onClick={() => {
              if (window.confirm(`Delete sheet "${sheet.name}"? You can undo this.`)) run("delete_sheet", { sheet: sheet.id }, false);
            }}
          >
            Delete
          </button>
        </span>
        {busy && <span className="sheet-busy">{busy}</span>}
      </div>
    </section>
  );
}

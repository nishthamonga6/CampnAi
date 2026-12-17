"use client";

import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type ClipboardEvent,
  type CSSProperties,
  type KeyboardEvent,
} from "react";
import { colToLetters, normalizeRange, parseRange, rangeContains, toA1, type RangeRef } from "@/lib/workbook/address";
import type { SheetView } from "@/lib/workbook/display";
import { getCell } from "@/lib/workbook/model";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, type Border, type CellStyle, type Sheet, type ValidationRule } from "@/lib/workbook/types";

export type GridSelection = { anchor: { row: number; col: number }; focus: { row: number; col: number } };

const ROW_HEADER_WIDTH = 46;
const HEADER_HEIGHT = 26;
const OVERSCAN = 8;

export function selectionRange(selection: GridSelection): RangeRef {
  return normalizeRange({ r1: selection.anchor.row, c1: selection.anchor.col, r2: selection.focus.row, c2: selection.focus.col });
}

function borderCss(border: Border | undefined) {
  if (!border) return undefined;
  const width = border.style === "thick" ? 3 : border.style === "medium" || border.style === "double" ? 2 : 1;
  const style = border.style === "dashed" ? "dashed" : border.style === "dotted" ? "dotted" : border.style === "double" ? "double" : "solid";
  return `${border.style === "double" ? 3 : width}px ${style} ${border.color}`;
}

export function cellCss(style: CellStyle | undefined, isNumber: boolean, isError: boolean): CSSProperties {
  const css: CSSProperties = {};
  if (style?.bold) css.fontWeight = 700;
  if (style?.italic) css.fontStyle = "italic";
  const decorations = [style?.underline ? "underline" : "", style?.strike ? "line-through" : ""].filter(Boolean);
  if (decorations.length) css.textDecoration = decorations.join(" ");
  if (style?.fontFamily) css.fontFamily = `"${style.fontFamily}", ui-sans-serif, system-ui, sans-serif`;
  if (style?.fontSize) css.fontSize = `${Math.round(style.fontSize * 1.333)}px`;
  if (style?.color) css.color = style.color;
  if (isError) css.color = "#C62828";
  if (style?.fill) css.background = style.fill;
  css.textAlign = style?.hAlign ?? (isNumber ? "right" : "left");
  css.verticalAlign = style?.vAlign === "top" ? "top" : style?.vAlign === "middle" ? "middle" : "bottom";
  if (style?.wrap) {
    css.whiteSpace = "pre-wrap";
    css.wordBreak = "break-word";
  }
  const top = borderCss(style?.borderTop);
  const bottom = borderCss(style?.borderBottom);
  const left = borderCss(style?.borderLeft);
  const right = borderCss(style?.borderRight);
  if (top) css.borderTop = top;
  if (bottom) css.borderBottom = bottom;
  if (left) css.borderLeft = left;
  if (right) css.borderRight = right;
  return css;
}

function validationFor(sheet: Sheet, row: number, col: number): ValidationRule | undefined {
  return sheet.validations.find((rule) => {
    const range = parseRange(rule.range, sheet);
    return range ? rangeContains(range, row, col) : false;
  });
}

export function SheetGrid({
  sheet,
  view,
  selection,
  onSelectionChange,
  onCommitEdit,
  onClear,
  onPaste,
  onResizeColumn,
  onShortcut,
  readOnly,
  extraHiddenRows,
}: {
  sheet: Sheet;
  view: SheetView;
  selection: GridSelection;
  onSelectionChange: (selection: GridSelection) => void;
  onCommitEdit: (row: number, col: number, raw: string) => boolean;
  onClear: (range: RangeRef) => void;
  onPaste: (row: number, col: number, rows: string[][]) => void;
  onResizeColumn: (col: number, width: number) => void;
  onShortcut: (key: string, shift: boolean) => boolean;
  readOnly: boolean;
  extraHiddenRows: Set<number> | null;
}) {
  const scrollRef = useRef<HTMLDivElement>(null);
  const [scrollTop, setScrollTop] = useState(0);
  const [viewportHeight, setViewportHeight] = useState(560);
  const [editing, setEditing] = useState<{ row: number; col: number; value: string } | null>(null);
  const [dragWidth, setDragWidth] = useState<{ col: number; width: number } | null>(null);
  const dragging = useRef(false);
  const frame = useRef<number | null>(null);

  const colCount = sheet.colCount;
  const widths = useMemo(
    () => Array.from({ length: colCount }, (_, c) => (dragWidth?.col === c ? dragWidth.width : sheet.colWidths[String(c)] ?? DEFAULT_COL_WIDTH)),
    [colCount, sheet.colWidths, dragWidth],
  );
  const colLefts = useMemo(() => {
    const lefts: number[] = [];
    let x = ROW_HEADER_WIDTH;
    for (const w of widths) {
      lefts.push(x);
      x += w;
    }
    return lefts;
  }, [widths]);
  const totalWidth = ROW_HEADER_WIDTH + widths.reduce((a, b) => a + b, 0);

  const freezeRows = Math.min(sheet.freeze.rows, sheet.rowCount);
  const freezeCols = Math.min(sheet.freeze.cols, colCount);

  // Visible (not filtered) rows, split into frozen and scrolling.
  const filterHidden = view.hiddenRows;
  const rowCount = sheet.rowCount;
  const rowHeights = sheet.rowHeights;
  const { frozenRows, bodyRows, bodyOffsets, bodyHeight, frozenTops } = useMemo(() => {
    const frozen: number[] = [];
    const body: number[] = [];
    for (let row = 0; row < rowCount; row++) {
      if (row < freezeRows) {
        frozen.push(row);
        continue;
      }
      if (filterHidden.has(row) || (extraHiddenRows !== null && extraHiddenRows.has(row))) continue;
      body.push(row);
    }
    const tops: number[] = [];
    let y = HEADER_HEIGHT;
    for (const row of frozen) {
      tops.push(y);
      y += rowHeights[String(row)] ?? DEFAULT_ROW_HEIGHT;
    }
    const offsets: number[] = [];
    let acc = 0;
    for (const row of body) {
      offsets.push(acc);
      acc += rowHeights[String(row)] ?? DEFAULT_ROW_HEIGHT;
    }
    return { frozenRows: frozen, bodyRows: body, bodyOffsets: offsets, bodyHeight: acc, frozenTops: tops };
  }, [rowCount, rowHeights, filterHidden, extraHiddenRows, freezeRows]);

  const frozenHeight = frozenRows.reduce((sum, row) => sum + (sheet.rowHeights[String(row)] ?? DEFAULT_ROW_HEIGHT), 0);
  // Body rows sit below the sticky header and frozen rows, so a body row at
  // offset o is visible once scrollTop reaches o.
  const bodyScroll = scrollTop;
  let start = 0;
  {
    let lo = 0;
    let hi = bodyOffsets.length - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (bodyOffsets[mid] < bodyScroll) lo = mid + 1;
      else hi = mid - 1;
    }
    start = Math.max(0, hi - OVERSCAN);
  }
  let end = start;
  while (end < bodyRows.length && bodyOffsets[end] < bodyScroll + viewportHeight) end++;
  end = Math.min(bodyRows.length, end + OVERSCAN);
  const renderedBody = bodyRows.slice(start, end);
  const topPad = bodyOffsets[start] ?? 0;
  const bottomPad = Math.max(0, bodyHeight - (bodyOffsets[end] ?? bodyHeight));

  // Merges.
  const merges = useMemo(() => {
    const starts = new Map<string, RangeRef>();
    const covered = new Set<string>();
    for (const text of sheet.merges) {
      const range = parseRange(text, sheet);
      if (!range) continue;
      starts.set(toA1(range.r1, range.c1), range);
      for (let r = range.r1; r <= range.r2; r++) {
        for (let c = range.c1; c <= range.c2; c++) if (r !== range.r1 || c !== range.c1) covered.add(toA1(r, c));
      }
    }
    return { starts, covered };
  }, [sheet]);

  const renderedSet = useMemo(() => new Set([...frozenRows, ...renderedBody]), [frozenRows, renderedBody]);
  const range = selectionRange(selection);
  const active = selection.focus;

  useLayoutEffect(() => {
    const element = scrollRef.current;
    if (!element) return;
    const observer = new ResizeObserver(() => setViewportHeight(element.clientHeight));
    observer.observe(element);
    setViewportHeight(element.clientHeight);
    return () => observer.disconnect();
  }, []);

  const handleScroll = () => {
    if (frame.current !== null) return;
    frame.current = requestAnimationFrame(() => {
      frame.current = null;
      setScrollTop(scrollRef.current?.scrollTop ?? 0);
    });
  };

  // Keep the active cell in view after keyboard navigation.
  const scrollIntoView = useCallback(
    (row: number, col: number) => {
      const element = scrollRef.current;
      if (!element) return;
      const bodyIndex = bodyRows.indexOf(row);
      if (bodyIndex >= 0) {
        const top = HEADER_HEIGHT + frozenHeight + bodyOffsets[bodyIndex];
        const height = sheet.rowHeights[String(row)] ?? DEFAULT_ROW_HEIGHT;
        if (top - HEADER_HEIGHT - frozenHeight < element.scrollTop) element.scrollTop = top - HEADER_HEIGHT - frozenHeight;
        else if (top + height > element.scrollTop + element.clientHeight) element.scrollTop = top + height - element.clientHeight;
      }
      if (col >= freezeCols) {
        const frozenWidth = colLefts[freezeCols] ?? ROW_HEADER_WIDTH;
        const left = colLefts[col];
        const width = widths[col];
        if (left - frozenWidth < element.scrollLeft) element.scrollLeft = left - frozenWidth;
        else if (left + width > element.scrollLeft + element.clientWidth) element.scrollLeft = left + width - element.clientWidth;
      }
    },
    [bodyOffsets, bodyRows, colLefts, freezeCols, frozenHeight, sheet.rowHeights, widths],
  );

  const visibleRowsAll = useMemo(() => [...frozenRows, ...bodyRows], [frozenRows, bodyRows]);

  // Bring the focused cell into view when the selection is set from outside the grid.
  const focusRow = selection.focus.row;
  const focusCol = selection.focus.col;
  useEffect(() => {
    scrollIntoView(focusRow, focusCol);
    // Only when the focused cell changes, not when the grid re-measures.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [focusRow, focusCol]);

  const move = (dRow: number, dCol: number, extend: boolean) => {
    const index = visibleRowsAll.indexOf(selection.focus.row);
    const nextIndex = Math.min(visibleRowsAll.length - 1, Math.max(0, (index < 0 ? 0 : index) + dRow));
    const row = visibleRowsAll[nextIndex] ?? 0;
    const col = Math.min(colCount - 1, Math.max(0, selection.focus.col + dCol));
    const focus = { row, col };
    onSelectionChange(extend ? { anchor: selection.anchor, focus } : { anchor: focus, focus });
    scrollIntoView(row, col);
  };

  const startEdit = (row: number, col: number, initial?: string) => {
    if (readOnly) return;
    const cell = getCell(sheet, row, col);
    const raw = cell?.f ?? (cell?.v === undefined || cell?.v === null ? "" : String(cell.v));
    setEditing({ row, col, value: initial ?? raw });
  };

  const commitEdit = (moveRow: number, moveCol: number) => {
    if (!editing) return;
    const ok = onCommitEdit(editing.row, editing.col, editing.value);
    if (!ok) return;
    setEditing(null);
    scrollRef.current?.focus();
    move(moveRow, moveCol, false);
  };

  const handleKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    if (editing) return;
    const meta = event.metaKey || event.ctrlKey;
    if (meta && onShortcut(event.key.toLowerCase(), event.shiftKey)) {
      event.preventDefault();
      return;
    }
    switch (event.key) {
      case "ArrowUp": event.preventDefault(); move(-1, 0, event.shiftKey); return;
      case "ArrowDown": event.preventDefault(); move(1, 0, event.shiftKey); return;
      case "ArrowLeft": event.preventDefault(); move(0, -1, event.shiftKey); return;
      case "ArrowRight": event.preventDefault(); move(0, 1, event.shiftKey); return;
      case "Tab": event.preventDefault(); move(0, event.shiftKey ? -1 : 1, false); return;
      case "Enter":
      case "F2":
        event.preventDefault();
        startEdit(active.row, active.col);
        return;
      case "Delete":
      case "Backspace":
        event.preventDefault();
        if (!readOnly) onClear(range);
        return;
    }
    if (!meta && !event.altKey && event.key.length === 1) {
      event.preventDefault();
      startEdit(active.row, active.col, event.key);
    }
  };

  const handleCopy = (event: ClipboardEvent<HTMLDivElement>) => {
    if (editing) return;
    const lines: string[] = [];
    for (let row = range.r1; row <= range.r2; row++) {
      if (view.hiddenRows.has(row)) continue;
      const cells: string[] = [];
      for (let col = range.c1; col <= range.c2; col++) cells.push(view.display(row, col).text);
      lines.push(cells.join("\t"));
    }
    event.clipboardData.setData("text/plain", lines.join("\n"));
    event.preventDefault();
  };

  const handlePaste = (event: ClipboardEvent<HTMLDivElement>) => {
    if (editing || readOnly) return;
    const text = event.clipboardData.getData("text/plain");
    if (!text) return;
    event.preventDefault();
    const rows = text.replace(/\r/g, "").replace(/\n$/, "").split("\n").map((line) => line.split("\t"));
    onPaste(range.r1, range.c1, rows);
  };

  useEffect(() => {
    const stop = () => {
      dragging.current = false;
    };
    window.addEventListener("mouseup", stop);
    return () => window.removeEventListener("mouseup", stop);
  }, []);

  const startResize = (col: number, startX: number) => {
    const startWidth = widths[col];
    const onMove = (e: MouseEvent) => setDragWidth({ col, width: Math.max(30, Math.min(800, startWidth + e.clientX - startX)) });
    const onUp = (e: MouseEvent) => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
      setDragWidth(null);
      onResizeColumn(col, Math.max(30, Math.min(800, startWidth + e.clientX - startX)));
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  };

  const renderRow = (row: number, frozenIndex: number) => {
    const height = sheet.rowHeights[String(row)] ?? DEFAULT_ROW_HEIGHT;
    const frozen = frozenIndex >= 0;
    const rowStyle: CSSProperties = { height };
    const stickyTop = frozen ? frozenTops[frozenIndex] : undefined;
    return (
      <tr key={row} style={rowStyle} className={frozen ? "is-frozen-row" : undefined}>
        <th
          className={`grid-row-header${row >= range.r1 && row <= range.r2 ? " is-selected" : ""}`}
          style={{ top: stickyTop, zIndex: frozen ? 4 : 2 }}
          onMouseDown={(e) => {
            e.preventDefault();
            scrollRef.current?.focus();
            onSelectionChange(
              e.shiftKey
                ? { anchor: { row: selection.anchor.row, col: 0 }, focus: { row, col: colCount - 1 } }
                : { anchor: { row, col: 0 }, focus: { row, col: colCount - 1 } },
            );
          }}
        >
          {row + 1}
        </th>
        {widths.map((_, col) => {
          const key = toA1(row, col);
          if (merges.covered.has(key)) {
            const owner = [...merges.starts.values()].find((m) => rangeContains(m, row, col));
            if (owner && renderedSet.has(owner.r1)) return null;
          }
          const merge = merges.starts.get(key);
          let rowSpan = 1;
          let colSpan = 1;
          if (merge) {
            colSpan = merge.c2 - merge.c1 + 1;
            for (let r = merge.r1 + 1; r <= merge.r2; r++) if (renderedSet.has(r)) rowSpan++;
          }
          const display = view.display(row, col);
          const css = cellCss(display.style, display.isNumber, display.isError);
          const frozenCol = col < freezeCols;
          if (frozenCol || frozen) {
            css.position = "sticky";
            if (frozenCol) css.left = colLefts[col];
            if (frozen) css.top = stickyTop;
            css.zIndex = frozenCol && frozen ? 3 : 1;
            if (!css.background) css.background = "#fff";
          }
          const selected = rangeContains(range, row, col);
          const isActive = active.row === row && active.col === col;
          const isEditing = editing?.row === row && editing.col === col;
          const validation = isEditing || isActive ? validationFor(sheet, row, col) : undefined;
          return (
            <td
              key={col}
              rowSpan={rowSpan > 1 ? rowSpan : undefined}
              colSpan={colSpan > 1 ? colSpan : undefined}
              className={`grid-cell${selected ? " is-selected" : ""}${isActive ? " is-active" : ""}`}
              style={css}
              title={display.text.length > 18 ? display.text : undefined}
              onMouseDown={(e) => {
                if (isEditing) return;
                e.preventDefault();
                scrollRef.current?.focus();
                if (editing) commitEdit(0, 0);
                dragging.current = true;
                const focus = { row, col };
                onSelectionChange(e.shiftKey ? { anchor: selection.anchor, focus } : { anchor: focus, focus });
              }}
              onMouseEnter={() => {
                if (dragging.current) onSelectionChange({ anchor: selection.anchor, focus: { row, col } });
              }}
              onDoubleClick={() => startEdit(row, col)}
            >
              {isEditing ? (
                validation?.type === "list" ? (
                  <select
                    autoFocus
                    className="grid-editor"
                    value={editing.value}
                    onChange={(e) => {
                      const value = e.currentTarget.value;
                      if (onCommitEdit(row, col, value)) {
                        setEditing(null);
                        scrollRef.current?.focus();
                      }
                    }}
                    onKeyDown={(e) => {
                      if (e.key === "Escape") {
                        setEditing(null);
                        scrollRef.current?.focus();
                      }
                    }}
                    onBlur={() => setEditing(null)}
                  >
                    <option value="">—</option>
                    {(validation.values ?? []).map((v) => (
                      <option key={v} value={v}>{v}</option>
                    ))}
                  </select>
                ) : (
                  <input
                    autoFocus
                    className="grid-editor"
                    value={editing.value}
                    onChange={(e) => setEditing({ ...editing, value: e.currentTarget.value })}
                    onKeyDown={(e) => {
                      if (e.key === "Enter") {
                        e.preventDefault();
                        commitEdit(1, 0);
                      } else if (e.key === "Tab") {
                        e.preventDefault();
                        commitEdit(0, e.shiftKey ? -1 : 1);
                      } else if (e.key === "Escape") {
                        setEditing(null);
                        scrollRef.current?.focus();
                      }
                    }}
                    onBlur={() => commitEdit(0, 0)}
                  />
                )
              ) : (
                <>
                  <span className="grid-cell-text">{display.text}</span>
                  {isActive && validation?.type === "list" && !readOnly && (
                    <button
                      type="button"
                      className="grid-dropdown"
                      aria-label="Choose a value"
                      onMouseDown={(e) => {
                        e.stopPropagation();
                        e.preventDefault();
                        startEdit(row, col);
                      }}
                    >
                      ▾
                    </button>
                  )}
                </>
              )}
            </td>
          );
        })}
      </tr>
    );
  };

  return (
    <div
      ref={scrollRef}
      className="sheet-grid-scroll"
      tabIndex={0}
      role="grid"
      aria-label={`Sheet ${sheet.name}`}
      aria-rowcount={sheet.rowCount}
      aria-colcount={colCount}
      onScroll={handleScroll}
      onKeyDown={handleKeyDown}
      onCopy={handleCopy}
      onPaste={handlePaste}
    >
      <table className="sheet-grid" style={{ width: totalWidth }}>
        <colgroup>
          <col style={{ width: ROW_HEADER_WIDTH }} />
          {widths.map((w, i) => (
            <col key={i} style={{ width: w }} />
          ))}
        </colgroup>
        <thead>
          <tr style={{ height: HEADER_HEIGHT }}>
            <th className="grid-corner" />
            {widths.map((_, col) => (
              <th
                key={col}
                className={`grid-col-header${col >= range.c1 && col <= range.c2 ? " is-selected" : ""}`}
                style={col < freezeCols ? { left: colLefts[col], zIndex: 6 } : undefined}
                onMouseDown={(e) => {
                  e.preventDefault();
                  scrollRef.current?.focus();
                  const last = Math.max(sheet.rowCount - 1, 0);
                  onSelectionChange(
                    e.shiftKey
                      ? { anchor: { row: 0, col: selection.anchor.col }, focus: { row: last, col } }
                      : { anchor: { row: 0, col }, focus: { row: last, col } },
                  );
                }}
              >
                {colToLetters(col)}
                <span
                  className="grid-resize-handle"
                  onMouseDown={(e) => {
                    e.stopPropagation();
                    e.preventDefault();
                    startResize(col, e.clientX);
                  }}
                />
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {frozenRows.map((row, i) => renderRow(row, i))}
          {topPad > 0 && (
            <tr aria-hidden="true" style={{ height: topPad }}>
              <td colSpan={colCount + 1} className="grid-spacer" />
            </tr>
          )}
          {renderedBody.map((row) => renderRow(row, -1))}
          {bottomPad > 0 && (
            <tr aria-hidden="true" style={{ height: bottomPad }}>
              <td colSpan={colCount + 1} className="grid-spacer" />
            </tr>
          )}
        </tbody>
      </table>
    </div>
  );
}

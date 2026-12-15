import { colToLetters, lettersToCol, parseRange, toA1, type RangeRef } from "./address.ts";
import {
  MAX_COLS,
  MAX_ROWS,
  MIN_COLS,
  MIN_ROWS,
  type Cell,
  type CellStyle,
  type CellValue,
  type Sheet,
  type Workbook,
} from "./types.ts";

export function createSheet(id: string, name: string, rowCount = MIN_ROWS, colCount = MIN_COLS): Sheet {
  return {
    id,
    name,
    cells: {},
    rowCount: clamp(rowCount, MIN_ROWS, MAX_ROWS),
    colCount: clamp(colCount, MIN_COLS, MAX_COLS),
    colWidths: {},
    rowHeights: {},
    columnStyles: {},
    merges: [],
    freeze: { rows: 0, cols: 0 },
    conditionalFormats: [],
    validations: [],
    filter: null,
    banding: null,
  };
}

export function createWorkbook(id: string, sheetId: string, now: string): Workbook {
  return {
    version: 1,
    id,
    name: "CampnAi workbook",
    sheets: [createSheet(sheetId, "Sheet1")],
    activeSheetId: sheetId,
    templates: [],
    defaultTemplateId: null,
    updatedAt: now,
  };
}

export function clamp(value: number, min: number, max: number) {
  return Math.min(max, Math.max(min, value));
}

export function findSheet(workbook: Workbook, nameOrId: string | undefined | null): Sheet | null {
  if (!nameOrId) {
    return workbook.sheets.find((s) => s.id === workbook.activeSheetId) ?? workbook.sheets[0] ?? null;
  }
  const wanted = nameOrId.trim().toLowerCase();
  return (
    workbook.sheets.find((s) => s.id === nameOrId) ??
    workbook.sheets.find((s) => s.name.toLowerCase() === wanted) ??
    null
  );
}

export function replaceSheet(workbook: Workbook, sheet: Sheet): Workbook {
  return { ...workbook, sheets: workbook.sheets.map((s) => (s.id === sheet.id ? sheet : s)) };
}

/** Copy of a sheet whose top-level collections can be modified freely. */
export function editableSheet(sheet: Sheet): Sheet {
  return {
    ...sheet,
    cells: { ...sheet.cells },
    colWidths: { ...sheet.colWidths },
    rowHeights: { ...sheet.rowHeights },
    columnStyles: { ...sheet.columnStyles },
    merges: [...sheet.merges],
    freeze: { ...sheet.freeze },
    conditionalFormats: [...sheet.conditionalFormats],
    validations: [...sheet.validations],
  };
}

export function getCell(sheet: Sheet, row: number, col: number): Cell | undefined {
  return sheet.cells[toA1(row, col)];
}

/** Writes a cell into an editable sheet, dropping it entirely when empty. */
export function putCell(sheet: Sheet, row: number, col: number, cell: Cell | undefined) {
  const key = toA1(row, col);
  if (!cell || (cell.v === undefined || cell.v === null || cell.v === "") && !cell.f && !hasKeys(cell.s)) {
    delete sheet.cells[key];
    return;
  }
  const clean: Cell = {};
  if (cell.f) clean.f = cell.f;
  if (cell.v !== undefined && cell.v !== null && cell.v !== "") clean.v = cell.v;
  else if (cell.f && cell.v !== undefined) clean.v = cell.v;
  if (hasKeys(cell.s)) clean.s = cell.s;
  sheet.cells[key] = clean;
  if (row >= sheet.rowCount) sheet.rowCount = Math.min(MAX_ROWS, row + 1);
  if (col >= sheet.colCount) sheet.colCount = Math.min(MAX_COLS, col + 1);
}

function hasKeys(value: object | undefined) {
  return !!value && Object.keys(value).length > 0;
}

export function parseCellKey(key: string): { row: number; col: number } {
  const match = /^([A-Z]+)(\d+)$/.exec(key);
  if (!match) return { row: -1, col: -1 };
  return { row: Number(match[2]) - 1, col: lettersToCol(match[1]) };
}

/** Bounding box of cells with a value or formula, or null when the sheet is empty. */
export function usedRange(sheet: Sheet, includeStyled = false): RangeRef | null {
  let r2 = -1;
  let c2 = -1;
  let r1 = Number.POSITIVE_INFINITY;
  let c1 = Number.POSITIVE_INFINITY;
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!includeStyled && (cell.v === undefined || cell.v === null || cell.v === "") && !cell.f) continue;
    const { row, col } = parseCellKey(key);
    if (row < 0) continue;
    r1 = Math.min(r1, row);
    c1 = Math.min(c1, col);
    r2 = Math.max(r2, row);
    c2 = Math.max(c2, col);
  }
  return r2 < 0 ? null : { r1, c1, r2, c2 };
}

export function parseSheetRange(sheet: Sheet, range: string | undefined): RangeRef | null {
  if (!range || range.trim().toLowerCase() === "all") {
    const used = usedRange(sheet);
    return used ? { r1: 0, c1: 0, r2: used.r2, c2: used.c2 } : null;
  }
  const parsed = parseRange(range, { rowCount: lastUsedRow(sheet) + 1, colCount: lastUsedCol(sheet) + 1 });
  if (!parsed) return null;
  if (parsed.r2 >= MAX_ROWS || parsed.c2 >= MAX_COLS) return null;
  return parsed;
}

export function lastUsedRow(sheet: Sheet) {
  return Math.max(0, usedRange(sheet)?.r2 ?? 0);
}

export function lastUsedCol(sheet: Sheet) {
  return Math.max(0, usedRange(sheet)?.c2 ?? 0);
}

export function cellText(value: CellValue | undefined): string {
  if (value === null || value === undefined) return "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return String(value);
}

/** Header names of a row (1-based), keyed by column letter. */
export function headerMap(sheet: Sheet, headerRow: number): Array<{ letter: string; col: number; name: string }> {
  const used = usedRange(sheet);
  if (!used) return [];
  const out: Array<{ letter: string; col: number; name: string }> = [];
  for (let col = 0; col <= used.c2; col++) {
    const name = cellText(getCell(sheet, headerRow - 1, col)?.v).trim();
    out.push({ letter: colToLetters(col), col, name });
  }
  return out;
}

/** Resolves a column given as a letter ("D") or a header name ("Status"). */
export function resolveColumn(sheet: Sheet, column: string, headerRow = 1): number {
  const trimmed = column.trim();
  const byName = headerMap(sheet, headerRow).find((h) => h.name.toLowerCase() === trimmed.toLowerCase());
  if (byName) return byName.col;
  if (/^[A-Za-z]{1,3}$/.test(trimmed)) return lettersToCol(trimmed);
  return -1;
}

/** Guesses the header row: the first row whose filled cells are mostly text. */
export function detectHeaderRow(sheet: Sheet): number {
  const used = usedRange(sheet);
  if (!used) return 1;
  for (let row = used.r1; row <= Math.min(used.r2, used.r1 + 10); row++) {
    let filled = 0;
    let text = 0;
    for (let col = used.c1; col <= used.c2; col++) {
      const v = getCell(sheet, row, col)?.v;
      if (v === undefined || v === null || v === "") continue;
      filled++;
      if (typeof v === "string" && Number.isNaN(Number(v))) text++;
    }
    if (filled >= Math.max(2, Math.ceil((used.c2 - used.c1 + 1) * 0.6)) && text >= filled * 0.8) return row + 1;
  }
  return used.r1 + 1;
}

const NAMED_COLORS: Record<string, string> = {
  black: "#000000",
  white: "#FFFFFF",
  red: "#E53935",
  "light red": "#FFC7CE",
  "dark red": "#9C0006",
  green: "#43A047",
  "light green": "#C6EFCE",
  "dark green": "#006100",
  blue: "#1E88E5",
  "light blue": "#DDEBF7",
  "dark blue": "#1F4E79",
  navy: "#1F3864",
  yellow: "#FFEB3B",
  "light yellow": "#FFF2CC",
  orange: "#FB8C00",
  "light orange": "#FCE4D6",
  purple: "#8E24AA",
  "light purple": "#E4DFEC",
  pink: "#F8BBD0",
  gray: "#9E9E9E",
  grey: "#9E9E9E",
  "light gray": "#F2F2F2",
  "light grey": "#F2F2F2",
  "dark gray": "#595959",
  "dark grey": "#595959",
  teal: "#00897B",
};

/** Normalizes "#abc", "#AABBCC", "AABBCC" or a common color name to "#RRGGBB". */
export function normalizeColor(color: unknown): string | null {
  if (typeof color !== "string") return null;
  const text = color.trim().toLowerCase();
  if (NAMED_COLORS[text]) return NAMED_COLORS[text];
  const hex = text.replace(/^#/, "");
  if (/^[0-9a-f]{3}$/.test(hex)) {
    return `#${hex.split("").map((ch) => ch + ch).join("")}`.toUpperCase();
  }
  if (/^[0-9a-f]{6}$/.test(hex)) return `#${hex}`.toUpperCase();
  if (/^[0-9a-f]{8}$/.test(hex)) return `#${hex.slice(2)}`.toUpperCase();
  return null;
}

/** Merges a style patch; properties set to null in the patch are removed. */
export function mergeStyle(base: CellStyle | undefined, patch: Partial<Record<keyof CellStyle, unknown>>): CellStyle | undefined {
  const next: Record<string, unknown> = { ...(base ?? {}) };
  for (const [key, value] of Object.entries(patch)) {
    if (value === null) delete next[key];
    else if (value !== undefined) next[key] = value;
  }
  return Object.keys(next).length ? (next as CellStyle) : undefined;
}

export function isBlank(value: unknown) {
  return value === null || value === undefined || value === "";
}

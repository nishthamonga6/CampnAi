// Deterministic workbook operations. The same code runs on the server (inside
// Claude's tool loop) and in the browser (replaying confirmed operations and
// handling toolbar actions), so a change only counts once it has actually run.

import {
  colToLetters,
  lettersToCol,
  normalizeRange,
  parseA1,
  rangeContains,
  rangesOverlap,
  rangeSize,
  rangeToA1,
  toA1,
  type RangeRef,
} from "./address.ts";
import {
  adjustFormulaForStructuralChange,
  createCalculator,
  formatFormulaValue,
  isFormulaError,
  renameSheetInFormula,
  translateFormula,
  validateFormula,
  type FormulaValue,
} from "./formula.ts";
import {
  cellText,
  createSheet,
  detectHeaderRow,
  editableSheet,
  findSheet,
  getCell,
  headerMap,
  isBlank,
  mergeStyle,
  normalizeColor,
  parseCellKey,
  parseSheetRange,
  putCell,
  replaceSheet,
  resolveColumn,
  usedRange,
} from "./model.ts";
import {
  formatCellValue,
  isDateFormat,
  parseDateString,
  parseNumberString,
  resolveNumberFormat,
} from "./numfmt.ts";
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  MAX_COLS,
  MAX_ROWS,
  type Border,
  type BorderStyle,
  type Cell,
  type CellStyle,
  type CellValue,
  type Condition,
  type ConditionKind,
  type ConditionalRule,
  type FilterCondition,
  type Sheet,
  type Template,
  type ValidationRule,
  type Workbook,
} from "./types.ts";

export type EngineContext = {
  newId: () => string;
  now: string;
  /** Reference sheet the user attached (server only; embedded into recorded inputs). */
  reference?: Sheet | null;
};

export type ClientAction =
  | { type: "export"; format: "xlsx" | "csv"; sheetId?: string }
  | { type: "undo"; steps: number };

export type OperationOutcome = {
  workbook: Workbook;
  summary: string;
  data?: unknown;
  mutated: boolean;
  /** Structural changes (rows, sheets, layout, bulk data) are previewed before they are kept. */
  structural: boolean;
  focusSheetId?: string;
  clientAction?: ClientAction;
  /** Input to store for replay when it differs from the original (e.g. embedded template). */
  recordedInput?: Record<string, unknown>;
};

export class OperationError extends Error {}

type Input = Record<string, unknown>;

const MAX_CELLS_PER_OPERATION = 250_000;
const MAX_READ_CELLS = 2_000;

export const READ_ONLY_TOOLS = new Set([
  "get_workbook_overview",
  "read_range",
  "find_rows",
  "generate_formula",
  "analyze_reference_format",
]);

export function runOperation(workbook: Workbook, tool: string, input: Input, ctx: EngineContext): OperationOutcome {
  const handler = HANDLERS[tool];
  if (!handler) {
    throw new OperationError(`Unknown tool "${tool}".`);
  }
  const outcome = handler(workbook, input ?? {}, ctx);
  if (outcome.mutated) {
    outcome.workbook = { ...outcome.workbook, updatedAt: ctx.now };
  }
  return outcome;
}

export type RecordedOperation = {
  tool: string;
  input: Record<string, unknown>;
  /** Ids generated while the operation ran, replayed in order. */
  ids: string[];
  summary: string;
  structural: boolean;
  focusSheetId?: string;
  clientAction?: ClientAction;
};

/** Runs an operation and moves the active sheet to the one it changed. */
export function runAndFocus(workbook: Workbook, tool: string, input: Input, ctx: EngineContext): OperationOutcome {
  const outcome = runOperation(workbook, tool, input, ctx);
  if (outcome.mutated && outcome.focusSheetId && outcome.workbook.sheets.some((s) => s.id === outcome.focusSheetId)) {
    outcome.workbook = { ...outcome.workbook, activeSheetId: outcome.focusSheetId };
  }
  return outcome;
}

/** Re-runs operations confirmed by the server, using the ids and time it recorded. */
export function replayOperations(workbook: Workbook, operations: RecordedOperation[], now: string): Workbook {
  let next = workbook;
  for (const op of operations) {
    if (op.clientAction) continue;
    const ids = [...op.ids];
    next = runAndFocus(next, op.tool, op.input, {
      now,
      newId: () => {
        const id = ids.shift();
        if (!id) throw new OperationError("Replay ran out of recorded ids.");
        return id;
      },
    }).workbook;
  }
  return next;
}

// ---------------------------------------------------------------------------
// Input helpers

function str(input: Input, key: string, required = false): string | undefined {
  const value = input[key];
  if (typeof value === "string" && value.trim() !== "") return value;
  if (typeof value === "number") return String(value);
  if (required) throw new OperationError(`"${key}" is required.`);
  return undefined;
}

function num(input: Input, key: string, fallback?: number): number | undefined {
  const value = input[key];
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (typeof value === "string" && value.trim() !== "" && Number.isFinite(Number(value))) return Number(value);
  return fallback;
}

function bool(input: Input, key: string, fallback = false): boolean {
  const value = input[key];
  return typeof value === "boolean" ? value : fallback;
}

function obj(input: Input, key: string): Input | undefined {
  const value = input[key];
  return value && typeof value === "object" && !Array.isArray(value) ? (value as Input) : undefined;
}

function arr(input: Input, key: string): unknown[] {
  const value = input[key];
  return Array.isArray(value) ? value : [];
}

function requireSheet(workbook: Workbook, name: string | undefined): Sheet {
  let sheet = findSheet(workbook, name);
  if (!sheet && name) {
    // Accept a loose name ("mom profiles sheet", "uae") when it points at exactly one sheet.
    const squash = (text: string) => text.toLowerCase().replace(/\b(sheet|tab)\b/g, "").replace(/[^a-z0-9]+/g, "");
    const wanted = squash(name);
    const matches = wanted
      ? workbook.sheets.filter((s) => squash(s.name) === wanted || squash(s.name).includes(wanted) || wanted.includes(squash(s.name)))
      : [];
    const exact = matches.filter((s) => squash(s.name) === wanted);
    sheet = exact.length === 1 ? exact[0] : matches.length === 1 ? matches[0] : null;
  }
  if (!sheet) {
    const names = workbook.sheets.map((s) => `"${s.name}"`).join(", ");
    throw new OperationError(`Sheet "${name}" was not found. Available sheets: ${names}.`);
  }
  return sheet;
}

function requireRange(sheet: Sheet, range: string | undefined): RangeRef {
  const parsed = parseSheetRange(sheet, range);
  if (!parsed) {
    if (!range || range === "all") throw new OperationError(`Sheet "${sheet.name}" is empty.`);
    throw new OperationError(`"${range}" is not a valid range. Use A1 notation such as "A1:D20", "B:B" or "2:5".`);
  }
  return parsed;
}

function isWholeColumns(range: string | undefined) {
  if (!range) return false;
  const text = range.trim().toLowerCase();
  return text === "all" || /^\$?[a-z]{1,3}:\$?[a-z]{1,3}$/.test(text);
}

function columnsOf(range: string): { c1: number; c2: number } | null {
  const text = range.trim().replace(/\$/g, "").toUpperCase();
  const match = /^([A-Z]{1,3}):([A-Z]{1,3})$/.exec(text);
  if (!match) return null;
  const a = lettersToCol(match[1]);
  const b = lettersToCol(match[2]);
  return { c1: Math.min(a, b), c2: Math.max(a, b) };
}

function ensureSize(range: RangeRef) {
  if (rangeSize(range) > MAX_CELLS_PER_OPERATION) {
    throw new OperationError(
      `That range has ${rangeSize(range).toLocaleString()} cells, more than the ${MAX_CELLS_PER_OPERATION.toLocaleString()} allowed in one step. Use whole columns (e.g. "A:F") for column-wide formatting, or a smaller range.`,
    );
  }
}

/** Picks the value column for a summary when none was given: one named in the label, else the first numeric column. */
function summaryValueColumn(source: Sheet, headerRow: number, groupCol: number, label: string | undefined): number {
  const used = usedRange(source);
  if (!used) return -1;
  const wanted = (label ?? "").toLowerCase();
  let firstNumeric = -1;
  for (let col = used.c1; col <= used.c2; col++) {
    if (col === groupCol) continue;
    const header = cellText(getCell(source, headerRow - 1, col)?.v).trim().toLowerCase();
    if (header && wanted.includes(header)) return col;
    if (firstNumeric < 0) {
      for (let row = headerRow; row <= Math.min(used.r2, headerRow + 20); row++) {
        const value = getCell(source, row, col)?.v;
        if (typeof value === "number" && !isDateFormat(getCell(source, row, col)?.s?.numFmt ?? source.columnStyles[colToLetters(col)]?.numFmt)) {
          firstNumeric = col;
          break;
        }
      }
    }
  }
  return firstNumeric;
}

function quoteSheet(name: string) {
  return /^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

function uniqueSheetName(workbook: Workbook, wanted: string, ignoreId?: string) {
  const base = wanted.trim().slice(0, 60) || "Sheet";
  const taken = new Set(workbook.sheets.filter((s) => s.id !== ignoreId).map((s) => s.name.toLowerCase()));
  if (!taken.has(base.toLowerCase())) return base;
  for (let i = 2; ; i++) {
    const candidate = `${base} (${i})`;
    if (!taken.has(candidate.toLowerCase())) return candidate;
  }
}

function validSheetName(name: string) {
  if (/[\\/?*[\]:]/.test(name)) {
    throw new OperationError('Sheet names cannot contain \\ / ? * [ ] or :.');
  }
}

function plural(n: number, word: string) {
  return `${n.toLocaleString()} ${word}${n === 1 ? "" : "s"}`;
}

// ---------------------------------------------------------------------------
// Styles

const BORDER_STYLES: BorderStyle[] = ["thin", "medium", "thick", "dashed", "dotted", "double"];

function parseStyle(raw: Input | undefined): Partial<Record<keyof CellStyle, unknown>> {
  if (!raw) return {};
  const patch: Partial<Record<keyof CellStyle, unknown>> = {};
  for (const key of ["bold", "italic", "underline", "strike", "wrap"] as const) {
    if (raw[key] === null) patch[key] = null;
    else if (typeof raw[key] === "boolean") patch[key] = raw[key] ? true : null;
  }
  if (raw.fontFamily === null) patch.fontFamily = null;
  else if (typeof raw.fontFamily === "string" && raw.fontFamily.trim()) patch.fontFamily = raw.fontFamily.trim().slice(0, 60);
  if (raw.fontSize === null) patch.fontSize = null;
  else if (typeof raw.fontSize === "number") patch.fontSize = Math.min(72, Math.max(6, raw.fontSize));
  for (const key of ["color", "fill"] as const) {
    if (raw[key] === null || raw[key] === "none") patch[key] = null;
    else if (raw[key] !== undefined) {
      const color = normalizeColor(raw[key]);
      if (!color) throw new OperationError(`"${String(raw[key])}" is not a valid color. Use #RRGGBB.`);
      patch[key] = color;
    }
  }
  if (raw.hAlign === null || ["left", "center", "right"].includes(String(raw.hAlign))) patch.hAlign = raw.hAlign;
  if (raw.vAlign === null || ["top", "middle", "bottom"].includes(String(raw.vAlign))) patch.vAlign = raw.vAlign;
  if (raw.numFmt === null || raw.numFmt === "general") patch.numFmt = null;
  else if (typeof raw.numFmt === "string" && raw.numFmt.trim()) patch.numFmt = resolveNumberFormat(raw.numFmt);
  return patch;
}

function parseBorder(raw: Input | undefined): { sides: string; border: Border | null } | null {
  if (!raw) return null;
  const sides = typeof raw.sides === "string" ? raw.sides : "all";
  if (sides === "none") return { sides: "all", border: null };
  const style = BORDER_STYLES.includes(raw.style as BorderStyle) ? (raw.style as BorderStyle) : "thin";
  const color = normalizeColor(raw.color ?? "#BFBFBF") ?? "#BFBFBF";
  return { sides, border: { style, color } };
}

function borderPatchFor(range: RangeRef, row: number, col: number, sides: string, border: Border | null) {
  const patch: Partial<Record<keyof CellStyle, unknown>> = {};
  const value = border ?? null;
  const top = row === range.r1;
  const bottom = row === range.r2;
  const left = col === range.c1;
  const right = col === range.c2;
  const set = (side: "borderTop" | "borderBottom" | "borderLeft" | "borderRight") => {
    patch[side] = value;
  };
  switch (sides) {
    case "all":
      set("borderTop");
      set("borderBottom");
      set("borderLeft");
      set("borderRight");
      break;
    case "outline":
      if (top) set("borderTop");
      if (bottom) set("borderBottom");
      if (left) set("borderLeft");
      if (right) set("borderRight");
      break;
    case "inside":
      if (!bottom) set("borderBottom");
      if (!right) set("borderRight");
      break;
    case "horizontal":
      set("borderBottom");
      if (top) set("borderTop");
      break;
    case "top":
      if (top) set("borderTop");
      break;
    case "bottom":
      if (bottom) set("borderBottom");
      break;
    case "left":
      if (left) set("borderLeft");
      break;
    case "right":
      if (right) set("borderRight");
      break;
    default:
      throw new OperationError(`Unknown border sides "${sides}".`);
  }
  return patch;
}

/** Converts text values so a number/date format can apply to them. */
function coerceForFormat(value: CellValue | undefined, numFmt: string | undefined, dateOrder: "DMY" | "MDY" | "auto"): CellValue | undefined {
  if (typeof value !== "string" || !numFmt || numFmt === "@" || numFmt === "General") return value;
  if (isDateFormat(numFmt)) {
    return parseDateString(value, dateOrder) ?? value;
  }
  if (/^0\d/.test(value.trim()) || /^\+/.test(value.trim())) return value;
  const parsed = parseNumberString(value);
  return parsed ?? value;
}

function describeStyle(patch: Partial<Record<keyof CellStyle, unknown>>, border?: { sides: string; border: Border | null } | null) {
  const parts: string[] = [];
  for (const [key, value] of Object.entries(patch)) {
    if (value === null) parts.push(`removed ${key}`);
    else if (value === true) parts.push(key);
    else parts.push(`${key} ${String(value)}`);
  }
  if (border) parts.push(border.border ? `${border.sides} ${border.border.style} borders` : "removed borders");
  return parts.join(", ") || "no changes";
}

/** Applies a style patch to a range, using column styles for whole columns. */
function styleRange(
  sheet: Sheet,
  rangeText: string | undefined,
  patch: Partial<Record<keyof CellStyle, unknown>>,
  border: { sides: string; border: Border | null } | null,
  coerce: boolean,
  dateOrder: "DMY" | "MDY" | "auto",
): { cells: number; label: string } {
  const whole = isWholeColumns(rangeText) && !border;
  if (whole) {
    const cols =
      rangeText && rangeText.trim().toLowerCase() !== "all"
        ? columnsOf(rangeText)
        : { c1: 0, c2: Math.max(0, usedRange(sheet)?.c2 ?? 0) };
    if (!cols) throw new OperationError(`"${rangeText}" is not a valid column range.`);
    const keys = Object.keys(patch);
    for (let col = cols.c1; col <= cols.c2; col++) {
      const letter = colToLetters(col);
      const next = mergeStyle(sheet.columnStyles[letter], patch);
      if (next) sheet.columnStyles[letter] = next;
      else delete sheet.columnStyles[letter];
    }
    let touched = 0;
    for (const [key, cell] of Object.entries(sheet.cells)) {
      const { row, col } = parseCellKey(key);
      if (col < cols.c1 || col > cols.c2) continue;
      let changed = false;
      const next: Cell = { ...cell };
      if (cell.s && keys.some((k) => k in cell.s!)) {
        const s = { ...cell.s } as Record<string, unknown>;
        for (const k of keys) delete s[k];
        next.s = Object.keys(s).length ? (s as CellStyle) : undefined;
        changed = true;
      }
      if (coerce && typeof patch.numFmt === "string") {
        const coerced = coerceForFormat(cell.v, patch.numFmt, dateOrder);
        if (coerced !== cell.v) {
          next.v = coerced;
          changed = true;
        }
      }
      if (changed) {
        putCell(sheet, row, col, next);
        touched++;
      }
    }
    const label = cols.c1 === cols.c2 ? `column ${colToLetters(cols.c1)}` : `columns ${colToLetters(cols.c1)}:${colToLetters(cols.c2)}`;
    return { cells: touched, label };
  }

  const range = requireRange(sheet, rangeText);
  ensureSize(range);
  for (let row = range.r1; row <= range.r2; row++) {
    for (let col = range.c1; col <= range.c2; col++) {
      const cell = getCell(sheet, row, col) ?? {};
      let s = mergeStyle(cell.s, patch);
      if (border) s = mergeStyle(s, borderPatchFor(range, row, col, border.sides, border.border));
      const v = coerce && typeof patch.numFmt === "string" ? coerceForFormat(cell.v, patch.numFmt, dateOrder) : cell.v;
      putCell(sheet, row, col, { ...cell, v, s });
    }
  }
  return { cells: rangeSize(range), label: rangeToA1(range) };
}

const HEADER_STYLE: CellStyle = {
  bold: true,
  color: "#FFFFFF",
  fill: "#1F4E79",
  hAlign: "center",
  vAlign: "middle",
  wrap: true,
  borderBottom: { style: "medium", color: "#1F3864" },
};

const PRESETS: Record<string, Partial<Record<keyof CellStyle, unknown>>> = {
  header: HEADER_STYLE,
  title: { bold: true, fontSize: 16, color: "#1F3864", fill: null, vAlign: "middle" },
  subtitle: { italic: true, fontSize: 12, color: "#595959" },
  total: { bold: true, borderTop: { style: "thin", color: "#1F3864" }, borderBottom: { style: "double", color: "#1F3864" } },
  good: { fill: "#C6EFCE", color: "#006100" },
  bad: { fill: "#FFC7CE", color: "#9C0006" },
  neutral: { fill: "#FFEB9C", color: "#9C5700" },
  note: { fill: "#FFFFCC", italic: true, color: "#595959", borderTop: { style: "thin", color: "#B2B2B2" }, borderBottom: { style: "thin", color: "#B2B2B2" }, borderLeft: { style: "thin", color: "#B2B2B2" }, borderRight: { style: "thin", color: "#B2B2B2" } },
  input: { fill: "#FFCC99", color: "#3F3F76" },
  highlight: { fill: "#FFF2CC" },
  clear: {
    bold: null, italic: null, underline: null, strike: null, fontFamily: null, fontSize: null, color: null, fill: null,
    hAlign: null, vAlign: null, wrap: null, borderTop: null, borderBottom: null, borderLeft: null, borderRight: null,
  },
};

// ---------------------------------------------------------------------------
// Values and display

function displayText(sheet: Sheet, row: number, col: number, calc: ReturnType<typeof createCalculator>): string {
  const cell = getCell(sheet, row, col);
  if (!cell) return "";
  const numFmt = cell.s?.numFmt ?? sheet.columnStyles[colToLetters(col)]?.numFmt;
  if (cell.f) {
    const value = calc.getValue(sheet.id, row, col);
    if (isFormulaError(value)) return value.error;
    return formatCellValue(value as CellValue, numFmt);
  }
  return formatCellValue(cell.v ?? null, numFmt);
}

function computedValue(sheet: Sheet, row: number, col: number, calc: ReturnType<typeof createCalculator>): FormulaValue {
  const cell = getCell(sheet, row, col);
  if (!cell) return null;
  if (cell.f) return calc.getValue(sheet.id, row, col);
  return cell.v ?? null;
}

function parseInputValue(raw: unknown): { v?: CellValue; f?: string } {
  if (raw === null || raw === undefined) return {};
  if (typeof raw === "number" || typeof raw === "boolean") return { v: raw };
  const text = String(raw);
  if (text.startsWith("=") && text.length > 1) {
    const check = validateFormula(text);
    if (!check.ok) throw new OperationError(`Formula ${text} is invalid: ${check.error}`);
    return { f: text };
  }
  return { v: text };
}

// ---------------------------------------------------------------------------
// Structural shifting

function shiftIndex(index: number, at: number, count: number): number | null {
  if (count > 0) return index >= at ? index + count : index;
  const removed = -count;
  if (index < at) return index;
  if (index < at + removed) return null;
  return index - removed;
}

function shiftRangeRef(range: RangeRef, axis: "row" | "col", at: number, count: number): RangeRef | null {
  const lo = axis === "row" ? range.r1 : range.c1;
  const hi = axis === "row" ? range.r2 : range.c2;
  let nlo: number;
  let nhi: number;
  if (count > 0) {
    nlo = lo >= at ? lo + count : lo;
    nhi = hi >= at ? hi + count : hi;
  } else {
    const removed = -count;
    const end = at + removed - 1;
    if (lo >= at && hi <= end) return null;
    nlo = lo < at ? lo : lo <= end ? at : lo - removed;
    nhi = hi < at ? hi : hi <= end ? at - 1 : hi - removed;
    if (nhi < nlo) return null;
  }
  return axis === "row" ? { ...range, r1: nlo, r2: nhi } : { ...range, c1: nlo, c2: nhi };
}

function shiftRangeText(text: string, sheet: Sheet, axis: "row" | "col", at: number, count: number): string | null {
  const range = parseSheetRange(sheet, text);
  if (!range) return null;
  const shifted = shiftRangeRef(range, axis, at, count);
  return shifted ? rangeToA1(shifted) : null;
}

function shiftLetter(letter: string, at: number, count: number): string | null {
  const col = lettersToCol(letter);
  if (col < 0) return letter;
  const next = shiftIndex(col, at, count);
  return next === null ? null : colToLetters(next);
}

/** Inserts (count > 0) or deletes (count < 0) rows/columns at a 0-based index. */
function shiftSheetStructure(workbook: Workbook, sheetId: string, axis: "row" | "col", at: number, count: number): Workbook {
  const original = workbook.sheets.find((s) => s.id === sheetId)!;
  const sheet = editableSheet(original);
  const cells: Record<string, Cell> = {};
  for (const [key, cell] of Object.entries(original.cells)) {
    const { row, col } = parseCellKey(key);
    const nr = axis === "row" ? shiftIndex(row, at, count) : row;
    const nc = axis === "col" ? shiftIndex(col, at, count) : col;
    if (nr === null || nc === null) continue;
    if (nr >= MAX_ROWS || nc >= MAX_COLS) continue;
    cells[toA1(nr, nc)] = cell;
  }
  sheet.cells = cells;

  const sizes = axis === "row" ? original.rowHeights : original.colWidths;
  const nextSizes: Record<string, number> = {};
  for (const [key, value] of Object.entries(sizes)) {
    const next = shiftIndex(Number(key), at, count);
    if (next !== null) nextSizes[String(next)] = value;
  }
  if (axis === "row") sheet.rowHeights = nextSizes;
  else sheet.colWidths = nextSizes;

  if (axis === "col") {
    const styles: Record<string, CellStyle> = {};
    for (const [letter, style] of Object.entries(original.columnStyles)) {
      const next = shiftLetter(letter, at, count);
      if (next) styles[next] = style;
    }
    sheet.columnStyles = styles;
  }

  if (axis === "row") sheet.rowCount = Math.max(1, Math.min(MAX_ROWS, original.rowCount + count));
  else sheet.colCount = Math.max(1, Math.min(MAX_COLS, original.colCount + count));

  sheet.merges = original.merges
    .map((m) => shiftRangeText(m, original, axis, at, count))
    .filter((m): m is string => !!m && m.includes(":"));
  sheet.conditionalFormats = original.conditionalFormats
    .map((rule): ConditionalRule | null => {
      const range = shiftRangeText(rule.range, original, axis, at, count);
      if (!range) return null;
      let testColumn = rule.testColumn;
      if (testColumn && axis === "col") {
        const next = shiftLetter(testColumn, at, count);
        if (!next) return null;
        testColumn = next;
      }
      return { ...rule, range, testColumn };
    })
    .filter((rule): rule is ConditionalRule => !!rule);
  sheet.validations = original.validations
    .map((rule) => {
      const range = shiftRangeText(rule.range, original, axis, at, count);
      return range ? { ...rule, range } : null;
    })
    .filter((rule): rule is ValidationRule => !!rule);
  if (original.banding) {
    const banding = { ...original.banding };
    if (axis === "row") {
      const header = shiftIndex(banding.headerRow - 1, at, count);
      sheet.banding = header === null ? null : { ...banding, headerRow: header + 1 };
    } else {
      const first = shiftLetter(banding.firstColumn, at, count);
      const last = shiftLetter(banding.lastColumn, at, count);
      sheet.banding = first && last ? { ...banding, firstColumn: first, lastColumn: last } : null;
    }
  }
  if (original.filter) {
    if (axis === "row") {
      const header = shiftIndex(original.filter.headerRow - 1, at, count);
      sheet.filter = header === null ? null : { ...original.filter, headerRow: header + 1 };
    } else {
      const conditions = original.filter.conditions
        .map((c) => {
          const column = shiftLetter(c.column, at, count);
          return column ? { ...c, column } : null;
        })
        .filter((c): c is FilterCondition => !!c);
      sheet.filter = conditions.length ? { ...original.filter, conditions } : null;
    }
  }

  let next = replaceSheet(workbook, sheet);
  // Keep formulas everywhere pointing at the same data.
  next = {
    ...next,
    sheets: next.sheets.map((s) => {
      let changed = false;
      const cellsCopy: Record<string, Cell> = {};
      for (const [key, cell] of Object.entries(s.cells)) {
        if (cell.f) {
          const f = adjustFormulaForStructuralChange(cell.f, {
            formulaSheetName: s.name,
            targetSheetName: original.name,
            axis,
            index: at,
            count,
          });
          if (f !== cell.f) {
            cellsCopy[key] = { ...cell, f };
            changed = true;
            continue;
          }
        }
        cellsCopy[key] = cell;
      }
      return changed ? { ...s, cells: cellsCopy } : s;
    }),
  };
  return next;
}

// ---------------------------------------------------------------------------
// Templates

function effectiveStyle(sheet: Sheet, row: number, col: number): CellStyle | undefined {
  const column = sheet.columnStyles[colToLetters(col)];
  const cell = getCell(sheet, row, col)?.s;
  if (!column) return cell;
  if (!cell) return column;
  return { ...column, ...cell };
}

function withoutFill(style: CellStyle | undefined): CellStyle | undefined {
  if (!style) return style;
  const rest = { ...style };
  delete rest.fill;
  return Object.keys(rest).length ? rest : undefined;
}

export function buildTemplate(sheet: Sheet, headerRow: number, name: string, id: string, now: string, description?: string): Template {
  const used = usedRange(sheet);
  const lastCol = used?.c2 ?? 0;
  const h = headerRow - 1;
  const firstData = h + 1;

  let banding: Template["banding"] = sheet.banding
    ? { evenFill: sheet.banding.evenFill, oddFill: sheet.banding.oddFill }
    : null;
  if (!banding && used && used.r2 >= firstData + 2) {
    const fills = (row: number) => effectiveStyle(sheet, row, 0)?.fill ?? "#FFFFFF";
    const a = fills(firstData);
    const b = fills(firstData + 1);
    if (a !== b && fills(firstData + 2) === a) banding = { oddFill: a, evenFill: b };
  }

  const columns = [];
  for (let col = 0; col <= lastCol; col++) {
    const nameText = cellText(getCell(sheet, h, col)?.v).trim();
    const dataCell = getCell(sheet, firstData, col);
    let cellStyle = effectiveStyle(sheet, firstData, col);
    if (banding) cellStyle = withoutFill(cellStyle);
    columns.push({
      name: nameText || colToLetters(col),
      width: sheet.colWidths[String(col)],
      headerStyle: effectiveStyle(sheet, h, col),
      cellStyle,
      formula: dataCell?.f,
    });
  }

  const conditionalFormats: Template["conditionalFormats"] = [];
  for (const rule of sheet.conditionalFormats) {
    const range = parseSheetRange(sheet, rule.range);
    if (!range) continue;
    const testCol = rule.testColumn ? lettersToCol(rule.testColumn) : range.c1;
    const columnName = columns[testCol]?.name;
    if (!columnName) continue;
    conditionalFormats.push({
      columnName,
      wholeRow: !!rule.testColumn && range.c2 > range.c1,
      condition: rule.condition,
      style: rule.style,
    });
  }

  const validations: Template["validations"] = [];
  for (const rule of sheet.validations) {
    const range = parseSheetRange(sheet, rule.range);
    const columnName = range ? columns[range.c1]?.name : undefined;
    if (!columnName) continue;
    validations.push({ columnName, type: rule.type, values: rule.values, min: rule.min, max: rule.max, strict: rule.strict });
  }

  const titleCells: Record<string, Cell> = {};
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (parseCellKey(key).row < h) titleCells[key] = cell;
  }
  const titleMerges = sheet.merges.filter((m) => {
    const r = parseSheetRange(sheet, m);
    return r ? r.r2 < h : false;
  });

  return {
    id,
    name,
    description,
    headerRow,
    headerHeight: sheet.rowHeights[String(h)],
    columns,
    freeze: { ...sheet.freeze },
    banding,
    conditionalFormats,
    validations,
    titleCells,
    titleMerges,
    createdAt: now,
  };
}

function normalizeHeader(name: string) {
  return name.toLowerCase().replace(/[^a-z0-9]/g, "");
}

function matchColumns(templateCols: Template["columns"], targetHeaders: Array<{ col: number; name: string }>) {
  const used = new Set<number>();
  const mapping: Array<number | null> = templateCols.map(() => null);
  // Exact (normalized) matches first, then containment.
  for (const pass of [0, 1]) {
    templateCols.forEach((tc, i) => {
      if (mapping[i] !== null) return;
      const want = normalizeHeader(tc.name);
      if (!want) return;
      const found = targetHeaders.find((h) => {
        if (used.has(h.col)) return false;
        const have = normalizeHeader(h.name);
        if (!have) return false;
        return pass === 0 ? have === want : have.includes(want) || want.includes(have);
      });
      if (found) {
        mapping[i] = found.col;
        used.add(found.col);
      }
    });
  }
  return mapping;
}

function applyTemplateToSheet(
  workbook: Workbook,
  target: Sheet,
  template: Template,
  options: { rearrange: boolean; headerRow: number; ctx: EngineContext },
): { workbook: Workbook; notes: string[] } {
  const notes: string[] = [];
  const h = options.headerRow - 1;
  let sheet = editableSheet(target);
  const used = usedRange(sheet);
  const lastRow = Math.max(used?.r2 ?? h, h);
  const targetHeaders = headerMap(sheet, options.headerRow).filter((x) => x.name);
  const mapping = matchColumns(template.columns, targetHeaders);

  // 1. Column order.
  if (options.rearrange) {
    const order: Array<{ from: number | null; name: string }> = template.columns.map((tc, i) => ({ from: mapping[i], name: tc.name }));
    const matched = new Set(mapping.filter((m): m is number => m !== null));
    for (const header of headerMap(sheet, options.headerRow)) {
      const hasData = Object.keys(sheet.cells).some((key) => parseCellKey(key).col === header.col);
      if (!matched.has(header.col) && hasData) order.push({ from: header.col, name: header.name });
    }
    const cells: Record<string, Cell> = {};
    for (const [key, cell] of Object.entries(sheet.cells)) {
      const { row } = parseCellKey(key);
      if (row < h) cells[key] = cell;
    }
    order.forEach((entry, newCol) => {
      if (entry.from === null) {
        cells[toA1(h, newCol)] = { v: entry.name };
        return;
      }
      for (let row = h; row <= lastRow; row++) {
        const cell = getCell(sheet, row, entry.from);
        if (!cell) continue;
        const f = cell.f ? translateFormula(cell.f, 0, newCol - entry.from) : undefined;
        cells[toA1(row, newCol)] = f ? { ...cell, f } : cell;
      }
    });
    sheet.cells = cells;
    sheet.colCount = Math.max(sheet.colCount, order.length);
    const added = order.filter((o) => o.from === null).map((o) => o.name);
    if (added.length) notes.push(`added empty columns: ${added.join(", ")}`);
    const extra = order.slice(template.columns.length).map((o) => o.name || "(unnamed)");
    if (extra.length) notes.push(`kept extra columns at the end: ${extra.join(", ")}`);
    mapping.splice(0, mapping.length, ...template.columns.map((_, i) => i));
  }

  // 2. Styles, widths, formulas per template column.
  const STYLE_KEYS: Array<keyof CellStyle> = [
    "bold", "italic", "underline", "strike", "fontFamily", "fontSize", "color", "fill", "hAlign", "vAlign", "wrap",
    "borderTop", "borderRight", "borderBottom", "borderLeft",
  ];
  const mappedCols: number[] = [];
  template.columns.forEach((tc, i) => {
    const col = mapping[i];
    if (col === null || col === undefined) return;
    mappedCols.push(col);
    const letter = colToLetters(col);
    const headerCell = getCell(sheet, h, col) ?? {};
    putCell(sheet, h, col, { ...headerCell, s: tc.headerStyle ? { ...tc.headerStyle } : undefined });
    if (tc.width) sheet.colWidths[String(col)] = tc.width;
    if (tc.cellStyle) sheet.columnStyles[letter] = { ...tc.cellStyle };
    else delete sheet.columnStyles[letter];
    const numFmt = tc.cellStyle?.numFmt;
    let columnHasData = false;
    for (let row = h + 1; row <= lastRow; row++) {
      const cell = getCell(sheet, row, col);
      if (!cell) continue;
      columnHasData ||= !isBlank(cell.v) || !!cell.f;
      const s = cell.s ? ({ ...cell.s } as Record<string, unknown>) : undefined;
      if (s) for (const key of STYLE_KEYS) delete s[key];
      if (s && numFmt) delete s.numFmt;
      const v = numFmt ? coerceForFormat(cell.v, numFmt, "auto") : cell.v;
      putCell(sheet, row, col, { ...cell, v, s: s && Object.keys(s).length ? (s as CellStyle) : undefined });
    }
    if (tc.formula && !columnHasData && lastRow > h) {
      const templateFirstData = template.headerRow; // 0-based index of first data row in template
      for (let row = h + 1; row <= lastRow; row++) {
        const rowHasData = Object.keys(sheet.cells).some((key) => {
          const p = parseCellKey(key);
          return p.row === row && p.col !== col && !isBlank(sheet.cells[key].v);
        });
        if (!rowHasData) continue;
        putCell(sheet, row, col, { ...(getCell(sheet, row, col) ?? {}), f: translateFormula(tc.formula, row - templateFirstData, col - i) });
      }
      notes.push(`filled formula for "${tc.name}"`);
    }
  });
  const unmatched = template.columns.filter((_, i) => mapping[i] === null).map((c) => c.name);
  if (unmatched.length) notes.push(`template columns not found in this sheet: ${unmatched.join(", ")} (use rearrange_columns to add them)`);

  if (template.headerHeight) sheet.rowHeights[String(h)] = template.headerHeight;
  if (template.freeze.rows || template.freeze.cols) {
    sheet.freeze = {
      rows: template.freeze.rows ? options.headerRow : 0,
      cols: template.freeze.cols,
    };
  }
  if (mappedCols.length) {
    const first = Math.min(...mappedCols);
    const last = Math.max(...mappedCols);
    sheet.banding = template.banding
      ? { headerRow: options.headerRow, firstColumn: colToLetters(first), lastColumn: colToLetters(last), evenFill: template.banding.evenFill, oddFill: template.banding.oddFill }
      : null;

    // 3. Rules re-targeted by column name.
    const headersNow = headerMap(sheet, options.headerRow);
    const colFor = (name: string) => headersNow.find((x) => normalizeHeader(x.name) === normalizeHeader(name))?.col;
    const dataRange = (c1: number, c2: number) => `${colToLetters(c1)}${options.headerRow + 1}:${colToLetters(c2)}${Math.max(lastRow + 1, options.headerRow + 1)}`;
    if (template.conditionalFormats.length) {
      sheet.conditionalFormats = [];
      for (const rule of template.conditionalFormats) {
        const col = colFor(rule.columnName);
        if (col === undefined) continue;
        sheet.conditionalFormats.push({
          id: options.ctx.newId(),
          range: rule.wholeRow ? dataRange(first, last) : dataRange(col, col),
          testColumn: rule.wholeRow ? colToLetters(col) : undefined,
          condition: rule.condition,
          style: rule.style,
        });
      }
    }
    if (template.validations.length) {
      sheet.validations = [];
      for (const rule of template.validations) {
        const col = colFor(rule.columnName);
        if (col === undefined) continue;
        sheet.validations.push({ id: options.ctx.newId(), range: dataRange(col, col), type: rule.type, values: rule.values, min: rule.min, max: rule.max, strict: rule.strict });
      }
    }
  }

  // 4. Title rows only when the target has room above the header.
  if (Object.keys(template.titleCells).length) {
    const targetTitleRowsEmpty = Object.keys(target.cells).every((key) => parseCellKey(key).row >= h);
    if (h >= template.headerRow - 1 && targetTitleRowsEmpty) {
      for (const [key, cell] of Object.entries(template.titleCells)) {
        const { row, col } = parseCellKey(key);
        putCell(sheet, row + (h - (template.headerRow - 1)), col, cell);
      }
      const offset = h - (template.headerRow - 1);
      for (const merge of template.titleMerges) {
        const r = parseSheetRange(sheet, merge);
        if (r) sheet.merges.push(rangeToA1({ ...r, r1: r.r1 + offset, r2: r.r2 + offset }));
      }
    } else {
      notes.push("title rows from the template were not added because this sheet has no empty rows above its header");
    }
  }

  sheet = { ...sheet };
  return { workbook: replaceSheet(workbook, sheet), notes };
}

function resolveTemplate(workbook: Workbook, input: Input, key: string, ctx: EngineContext): { template: Template; fromReference: boolean } {
  const embedded = obj(input, "_template");
  if (embedded) return { template: embedded as unknown as Template, fromReference: true };
  const source = str(input, key, true)!;
  if (source.toLowerCase() === "reference") {
    if (!ctx.reference) throw new OperationError("No reference file is attached to this request. Ask the user to attach the reference sheet.");
    const headerRow = detectHeaderRow(ctx.reference);
    return { template: buildTemplate(ctx.reference, headerRow, ctx.reference.name, "reference", ctx.now), fromReference: true };
  }
  const template =
    workbook.templates.find((t) => t.id === source) ??
    workbook.templates.find((t) => t.name.toLowerCase() === source.toLowerCase());
  if (template) return { template, fromReference: false };
  const sheet = findSheet(workbook, source);
  if (sheet) {
    return { template: buildTemplate(sheet, detectHeaderRow(sheet), sheet.name, `sheet:${sheet.id}`, ctx.now), fromReference: false };
  }
  throw new OperationError(`Template or sheet "${source}" was not found. Saved templates: ${workbook.templates.map((t) => `"${t.name}"`).join(", ") || "none"}.`);
}

function describeTemplate(template: Template) {
  return {
    name: template.name,
    headerRow: template.headerRow,
    columns: template.columns.map((c) => ({
      name: c.name,
      width: c.width,
      headerStyle: c.headerStyle,
      cellStyle: c.cellStyle,
      formula: c.formula,
    })),
    freeze: template.freeze,
    alternatingRows: template.banding,
    conditionalFormats: template.conditionalFormats,
    validations: template.validations,
    titleRows: Object.entries(template.titleCells).map(([cell, value]) => ({ cell, value: value.v ?? value.f, style: value.s })),
    titleMerges: template.titleMerges,
    notReproduced: "Charts, images, comments, pivot tables, rich text runs within a cell, and theme-only colors are not reproduced.",
  };
}

// ---------------------------------------------------------------------------
// Handlers

type Handler = (workbook: Workbook, input: Input, ctx: EngineContext) => OperationOutcome;

function done(workbook: Workbook, summary: string, extra: Partial<OperationOutcome> = {}): OperationOutcome {
  return { workbook, summary, mutated: true, structural: false, ...extra };
}

function readOnly(workbook: Workbook, summary: string, data: unknown): OperationOutcome {
  return { workbook, summary, data, mutated: false, structural: false };
}

function sheetEdit(workbook: Workbook, input: Input) {
  const original = requireSheet(workbook, str(input, "sheet"));
  return { original, sheet: editableSheet(original) };
}

const CONDITION_KINDS: ConditionKind[] = [
  "equals", "notEquals", "contains", "notContains", "startsWith", "greaterThan", "greaterThanOrEqual", "lessThan",
  "lessThanOrEqual", "between", "blank", "notBlank", "duplicate", "unique", "top", "bottom", "aboveAverage", "belowAverage", "formula",
];

function parseCondition(raw: Input | undefined): Condition {
  if (!raw) throw new OperationError('"condition" is required.');
  const kind = raw.kind as ConditionKind;
  if (!CONDITION_KINDS.includes(kind)) throw new OperationError(`Unknown condition kind "${String(raw.kind)}".`);
  const condition: Condition = { kind };
  if (typeof raw.value === "string" || typeof raw.value === "number") condition.value = raw.value;
  if (typeof raw.value2 === "string" || typeof raw.value2 === "number") condition.value2 = raw.value2;
  if (typeof raw.count === "number") condition.count = Math.max(1, Math.floor(raw.count));
  if (kind === "formula") {
    if (typeof raw.formula !== "string") throw new OperationError("A formula condition needs \"formula\".");
    const check = validateFormula(raw.formula.startsWith("=") ? raw.formula : `=${raw.formula}`);
    if (!check.ok) throw new OperationError(`Condition formula is invalid: ${check.error}`);
    condition.formula = raw.formula.startsWith("=") ? raw.formula : `=${raw.formula}`;
  }
  const needsValue = !["blank", "notBlank", "duplicate", "unique", "top", "bottom", "aboveAverage", "belowAverage", "formula"].includes(kind);
  if (needsValue && condition.value === undefined) throw new OperationError(`Condition "${kind}" needs a "value".`);
  if (kind === "between" && condition.value2 === undefined) throw new OperationError('Condition "between" needs "value2".');
  return condition;
}

function phoneFormat(value: string, pattern?: string): string | null {
  const hasPlus = value.trim().startsWith("+");
  const digits = value.replace(/\D/g, "");
  if (digits.length < 7) return null;
  if (pattern) {
    const slots = (pattern.match(/X/g) ?? []).length;
    if (digits.length < slots) return null;
    const use = digits.slice(digits.length - slots);
    let i = 0;
    return pattern.replace(/X/g, () => use[i++]);
  }
  if (digits.length === 10) return `${digits.slice(0, 3)}-${digits.slice(3, 6)}-${digits.slice(6)}`;
  if (digits.length > 10) {
    const cc = digits.slice(0, digits.length - 10);
    const rest = digits.slice(-10);
    return `+${cc} ${rest.slice(0, 5)} ${rest.slice(5)}`;
  }
  return hasPlus ? `+${digits}` : digits;
}

function titleCase(text: string) {
  return text.toLowerCase().replace(/(^|[\s\-'(])([a-z])/g, (_m, sep: string, ch: string) => sep + ch.toUpperCase());
}

function compareValues(a: FormulaValue, b: FormulaValue): number {
  const blankA = a === null || a === "";
  const blankB = b === null || b === "";
  if (blankA || blankB) return blankA === blankB ? 0 : blankA ? 1 : -1;
  const na = typeof a === "number";
  const nb = typeof b === "number";
  if (na && nb) return (a as number) - (b as number);
  if (na !== nb) return na ? -1 : 1;
  return formatFormulaValue(a).localeCompare(formatFormulaValue(b), undefined, { numeric: true, sensitivity: "base" });
}

const COMPACT_SUFFIX: Record<string, number> = {
  k: 1e3, thousand: 1e3,
  m: 1e6, mn: 1e6, mil: 1e6, million: 1e6,
  b: 1e9, bn: 1e9, billion: 1e9,
  l: 1e5, lac: 1e5, lacs: 1e5, lakh: 1e5, lakhs: 1e5,
  cr: 1e7, crore: 1e7, crores: 1e7,
};

const MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];

/** Date serial (days since 1899-12-30), like spreadsheet dates. */
function dateSerial(year: number, month: number, day: number): number | null {
  if (month < 1 || month > 12 || day < 1 || day > 31) return null;
  const time = Date.UTC(year, month - 1, day);
  if (new Date(time).getUTCDate() !== day) return null;
  return Math.round((time - Date.UTC(1899, 11, 30)) / 86_400_000);
}

function monthNumber(name: string) {
  const index = MONTHS.indexOf(name.slice(0, 3).toLowerCase());
  return index < 0 ? 0 : index + 1;
}

function fullYear(year: number) {
  return year < 100 ? year + (year < 50 ? 2000 : 1900) : year;
}

/** Short dates people type that the general date parser leaves as text: "5-Mar-26", "Dec'25", "March 2026". */
function parseLooseDate(text: string): number | null {
  let match = /^(\d{1,2})[ \-/]([A-Za-z]{3,9})[ \-/,']*(\d{2}|\d{4})$/.exec(text);
  if (match) {
    const month = monthNumber(match[2]);
    return month ? dateSerial(fullYear(+match[3]), month, +match[1]) : null;
  }
  match = /^([A-Za-z]{3,9})\.?[ \-/']*(\d{2}|\d{4})$/.exec(text);
  if (match) {
    const month = monthNumber(match[1]);
    return month ? dateSerial(fullYear(+match[2]), month, 1) : null;
  }
  return null;
}

/** Reads "12.5K", "₹2 Lakh" or "1,20,000" as an amount, or null. */
function parseAmount(text: string): number | null {
  const plain = parseNumberString(text);
  if (plain !== null) return plain;
  const compact = /^([-+]?)\s*(?:[$€£¥₹]|rs\.?|inr|usd)?\s*(\d[\d,]*(?:\.\d+)?|\.\d+)\s*([a-z]+)\.?$/i.exec(text);
  if (compact) {
    const factor = COMPACT_SUFFIX[compact[3].toLowerCase()];
    const amount = Number(compact[2].replace(/,/g, ""));
    if (factor && Number.isFinite(amount)) return (compact[1] === "-" ? -1 : 1) * amount * factor;
  }
  return null;
}

/**
 * The day/month order of slash dates in a column: "DMY" when any date can only
 * be day-first (15/03/2026), "MDY" when any can only be month-first
 * (03/15/2026), otherwise day-first, which is how dates are written in India.
 */
export function detectDateOrder(values: FormulaValue[]): "DMY" | "MDY" {
  let dmy = false;
  let mdy = false;
  for (const value of values) {
    if (typeof value !== "string") continue;
    const match = /^\s*(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})\s*$/.exec(value);
    if (!match) continue;
    if (+match[1] > 12) dmy = true;
    if (+match[2] > 12) mdy = true;
  }
  return mdy && !dmy ? "MDY" : "DMY";
}

/**
 * Reads text that people use for numbers in sheets ("12.5K", "1.2M", "₹2 Lakh",
 * "10K+", "4.5%", "1,20,000", "10-20K", "15-01-2026", "Dec'25") so sorting
 * compares the amounts, not the characters. Plain text comes back trimmed.
 */
export function sortableValue(value: FormulaValue, dateOrder: "DMY" | "MDY" = "DMY"): FormulaValue {
  if (typeof value === "boolean") return value ? 1 : 0;
  if (typeof value !== "string") return value;
  const text = value.trim().replace(/\+$/, "").trim();
  if (!text) return value.trim();
  const amount = parseAmount(text);
  if (amount !== null) return amount;
  const date = parseDateString(text, dateOrder) ?? parseLooseDate(text);
  if (date !== null) return date;
  // A range such as "10-20K" or "₹5,000 - ₹8,000" sorts by its lower end.
  const range = /^(.+?)\s*(?:-|–|to)\s*(.+)$/i.exec(text);
  if (range) {
    const high = parseAmount(range[2]);
    let low = parseAmount(range[1]);
    const suffix = /[a-z]+\.?$/i.exec(range[2].trim())?.[0];
    if (low !== null && high !== null && suffix && /^[\d.,\s]+$/.test(range[1].trim())) {
      low = parseAmount(`${range[1].trim()}${suffix}`) ?? low;
    }
    if (low !== null && high !== null) return low;
  }
  return text;
}

/** A label that marks a totals row, which stays at the bottom when sorting. */
function isTotalLabel(value: FormulaValue) {
  return typeof value === "string" && /^\s*(grand\s+)?(sub\s*)?totals?\s*:?\s*$/i.test(value);
}

function measureWidth(text: string, style: CellStyle | undefined) {
  const size = style?.fontSize ?? 11;
  const longestLine = text.split("\n").reduce((m, line) => Math.max(m, line.length), 0);
  const perChar = (size / 11) * 7.2 * (style?.bold ? 1.08 : 1);
  return Math.round(longestLine * perChar + 22);
}

const HANDLERS: Record<string, Handler> = {
  get_workbook_overview(workbook) {
    return readOnly(workbook, "Workbook overview", workbookOverview(workbook));
  },

  read_range(workbook, input) {
    const sheet = requireSheet(workbook, str(input, "sheet"));
    const range = requireRange(sheet, str(input, "range"));
    if (rangeSize(range) > MAX_READ_CELLS) {
      throw new OperationError(`Read at most ${MAX_READ_CELLS} cells at a time; "${rangeToA1(range)}" has ${rangeSize(range)}. Narrow the range or use find_rows.`);
    }
    const calc = createCalculator(workbook);
    const rows: string[][] = [];
    const formulas: Record<string, string> = {};
    const styles: Record<string, CellStyle> = {};
    for (let row = range.r1; row <= range.r2; row++) {
      const line: string[] = [];
      for (let col = range.c1; col <= range.c2; col++) {
        line.push(displayText(sheet, row, col, calc));
        const cell = getCell(sheet, row, col);
        if (cell?.f) formulas[toA1(row, col)] = cell.f;
        if (bool(input, "include_formatting")) {
          const s = effectiveStyle(sheet, row, col);
          if (s) styles[toA1(row, col)] = s;
        }
      }
      rows.push(line);
    }
    return readOnly(workbook, `Read ${rangeToA1(range)}`, {
      sheet: sheet.name,
      range: rangeToA1(range),
      rows,
      formulas,
      ...(bool(input, "include_formatting") ? { styles, columnStyles: sheet.columnStyles, merges: sheet.merges, conditionalFormats: sheet.conditionalFormats, validations: sheet.validations, banding: sheet.banding, freeze: sheet.freeze } : {}),
    });
  },

  find_rows(workbook, input) {
    const sheet = requireSheet(workbook, str(input, "sheet"));
    const query = (str(input, "query") ?? "").toLowerCase();
    const headerRow = num(input, "header_row") ?? detectHeaderRow(sheet);
    const max = Math.min(100, num(input, "max_results", 30)!);
    const columnFilter = str(input, "column");
    const filterCol = columnFilter ? resolveColumn(sheet, columnFilter, headerRow) : -1;
    if (columnFilter && filterCol < 0) throw new OperationError(`Column "${columnFilter}" was not found.`);
    const used = usedRange(sheet);
    if (!used) return readOnly(workbook, "Sheet is empty", { matches: [] });
    const headers = headerMap(sheet, headerRow);
    const calc = createCalculator(workbook);
    const matches: Array<{ row: number; values: Record<string, string> }> = [];
    let total = 0;
    for (let row = headerRow; row <= used.r2; row++) {
      const texts = headers.map((h) => displayText(sheet, row, h.col, calc));
      const haystack = filterCol >= 0 ? texts[filterCol] ?? "" : texts.join("\u0001");
      if (query && !haystack.toLowerCase().includes(query)) continue;
      if (texts.every((t) => !t)) continue;
      total++;
      if (matches.length < max) {
        matches.push({ row: row + 1, values: Object.fromEntries(headers.map((h, i) => [h.name || h.letter, texts[i]])) });
      }
    }
    return readOnly(workbook, `Found ${plural(total, "matching row")}`, { totalMatches: total, shown: matches.length, matches });
  },

  set_cell_values(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const start = parseA1(str(input, "start_cell", true)!);
    if (!start) throw new OperationError('"start_cell" must be a cell like "A1".');
    const values = arr(input, "values");
    if (!values.length || !values.every(Array.isArray)) throw new OperationError('"values" must be a 2D array of rows.');
    let written = 0;
    let overwritten = 0;
    const rows = values as unknown[][];
    if (rows.length * Math.max(...rows.map((r) => r.length)) > MAX_CELLS_PER_OPERATION) throw new OperationError("Too many values in one step.");
    rows.forEach((rowValues, i) => {
      rowValues.forEach((raw, j) => {
        const row = start.row + i;
        const col = start.col + j;
        if (row >= MAX_ROWS || col >= MAX_COLS) throw new OperationError("Values extend past the sheet limits.");
        const existing = getCell(sheet, row, col);
        if (existing && (!isBlank(existing.v) || existing.f)) overwritten++;
        const parsed = parseInputValue(raw);
        putCell(sheet, row, col, { s: existing?.s, ...parsed });
        written++;
      });
    });
    const end = toA1(start.row + rows.length - 1, start.col + Math.max(...rows.map((r) => r.length)) - 1);
    return done(replaceSheet(workbook, sheet), `Wrote ${plural(written, "cell")} in ${toA1(start.row, start.col)}:${end} on "${sheet.name}"${overwritten ? ` (replaced ${plural(overwritten, "existing value")})` : ""}.`, {
      structural: written > 50 || overwritten > 0,
      focusSheetId: sheet.id,
    });
  },

  clear_range(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const range = requireRange(sheet, str(input, "range", true));
    ensureSize(range);
    const what = str(input, "what") ?? "values";
    let cleared = 0;
    for (let row = range.r1; row <= range.r2; row++) {
      for (let col = range.c1; col <= range.c2; col++) {
        const cell = getCell(sheet, row, col);
        if (!cell) continue;
        cleared++;
        if (what === "all") putCell(sheet, row, col, undefined);
        else if (what === "formats") putCell(sheet, row, col, { v: cell.v, f: cell.f });
        else putCell(sheet, row, col, { s: cell.s });
      }
    }
    return done(replaceSheet(workbook, sheet), `Cleared ${what} in ${rangeToA1(range)} on "${sheet.name}" (${plural(cleared, "cell")}).`, {
      structural: what !== "formats",
      focusSheetId: sheet.id,
    });
  },

  format_cells(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const patch = parseStyle(obj(input, "style"));
    const border = parseBorder(obj(input, "border"));
    if (!Object.keys(patch).length && !border) throw new OperationError("Provide at least one style property or a border.");
    const ranges = arr(input, "ranges").filter((r): r is string => typeof r === "string");
    const single = str(input, "range");
    const targets = ranges.length ? ranges : [single ?? "all"];
    const dateOrder = (str(input, "date_order") as "DMY" | "MDY" | undefined) ?? "auto";
    const labels: string[] = [];
    for (const target of targets) {
      labels.push(styleRange(sheet, target, patch, border, bool(input, "convert_text_values", true), dateOrder).label);
    }
    return done(replaceSheet(workbook, sheet), `Formatted ${labels.join(", ")} on "${sheet.name}": ${describeStyle(patch, border)}.`, { focusSheetId: sheet.id });
  },

  format_headers(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const headerRow = num(input, "header_row") ?? detectHeaderRow(sheet);
    const used = usedRange(sheet);
    if (!used) throw new OperationError(`Sheet "${sheet.name}" is empty.`);
    const lastCol = used.c2;
    const custom = parseStyle(obj(input, "style"));
    const patch = { ...HEADER_STYLE, ...custom };
    const range = { r1: headerRow - 1, c1: used.c1, r2: headerRow - 1, c2: lastCol };
    for (let col = range.c1; col <= range.c2; col++) {
      const cell = getCell(sheet, range.r1, col) ?? {};
      putCell(sheet, range.r1, col, { ...cell, s: mergeStyle(cell.s, patch) });
    }
    if (!sheet.rowHeights[String(range.r1)]) sheet.rowHeights[String(range.r1)] = 32;
    const freeze = bool(input, "freeze", true);
    if (freeze) sheet.freeze = { ...sheet.freeze, rows: headerRow };
    return done(replaceSheet(workbook, sheet), `Formatted header row ${headerRow} (${rangeToA1(range)}) on "${sheet.name}"${freeze ? " and froze it" : ""}.`, { focusSheetId: sheet.id });
  },

  apply_cell_style(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const preset = (str(input, "preset", true) ?? "").toLowerCase();
    const rangeText = str(input, "range");
    if (preset === "alternating_rows" || preset === "professional_table") {
      const range = requireRange(sheet, rangeText);
      const evenFill = normalizeColor(input.even_fill ?? "#F2F6FC") ?? "#F2F6FC";
      const oddFill = normalizeColor(input.odd_fill ?? "#FFFFFF") ?? "#FFFFFF";
      if (preset === "professional_table") {
        ensureSize(range);
        for (let col = range.c1; col <= range.c2; col++) {
          const cell = getCell(sheet, range.r1, col) ?? {};
          putCell(sheet, range.r1, col, { ...cell, s: mergeStyle(cell.s, HEADER_STYLE) });
        }
        const border: Border = { style: "thin", color: "#D0D7E2" };
        for (let row = range.r1 + 1; row <= range.r2; row++) {
          for (let col = range.c1; col <= range.c2; col++) {
            const cell = getCell(sheet, row, col) ?? {};
            putCell(sheet, row, col, { ...cell, s: mergeStyle(cell.s, { borderTop: border, borderBottom: border, borderLeft: border, borderRight: border, vAlign: "middle" }) });
          }
        }
        sheet.rowHeights[String(range.r1)] = sheet.rowHeights[String(range.r1)] ?? 32;
        sheet.freeze = { ...sheet.freeze, rows: range.r1 + 1 };
      }
      sheet.banding = {
        headerRow: range.r1 + 1,
        firstColumn: colToLetters(range.c1),
        lastColumn: colToLetters(range.c2),
        evenFill,
        oddFill,
      };
      const label = preset === "professional_table" ? "a professional table style (header, borders, alternating rows, frozen header)" : "alternating row colors";
      return done(replaceSheet(workbook, sheet), `Applied ${label} to ${rangeToA1(range)} on "${sheet.name}".`, { focusSheetId: sheet.id });
    }
    if (preset === "remove_alternating_rows") {
      sheet.banding = null;
      return done(replaceSheet(workbook, sheet), `Removed alternating row colors on "${sheet.name}".`, { focusSheetId: sheet.id });
    }
    const patch = PRESETS[preset];
    if (!patch) throw new OperationError(`Unknown preset "${preset}". Use one of: ${[...Object.keys(PRESETS), "alternating_rows", "professional_table", "remove_alternating_rows"].join(", ")}.`);
    const { label } = styleRange(sheet, rangeText, patch, null, false, "auto");
    return done(replaceSheet(workbook, sheet), `Applied the "${preset}" style to ${label} on "${sheet.name}".`, { focusSheetId: sheet.id });
  },

  apply_conditional_formatting(workbook, input, ctx) {
    const { sheet } = sheetEdit(workbook, input);
    const range = requireRange(sheet, str(input, "range", true));
    const condition = parseCondition(obj(input, "condition"));
    const headerRow = num(input, "header_row") ?? detectHeaderRow(sheet);
    let testColumn: string | undefined;
    const testInput = str(input, "test_column");
    if (testInput) {
      const col = resolveColumn(sheet, testInput, headerRow);
      if (col < 0) throw new OperationError(`Column "${testInput}" was not found.`);
      testColumn = colToLetters(col);
    }
    const style = parseStyle(obj(input, "style"));
    const ruleStyle: ConditionalRule["style"] = {};
    for (const key of ["bold", "italic", "underline", "strike", "color", "fill"] as const) {
      if (style[key] !== undefined && style[key] !== null) (ruleStyle as Record<string, unknown>)[key] = style[key];
    }
    if (!Object.keys(ruleStyle).length) throw new OperationError("Give the rule a style, e.g. a fill color.");
    const rule: ConditionalRule = { id: ctx.newId(), range: rangeToA1(range), condition, testColumn, style: ruleStyle };
    sheet.conditionalFormats.push(rule);
    const what = testColumn ? `rows in ${rule.range} where column ${testColumn}` : `cells in ${rule.range} that are`;
    return done(replaceSheet(workbook, sheet), `Added a conditional rule on "${sheet.name}": ${what} ${condition.kind}${condition.value !== undefined ? ` "${condition.value}"` : ""} → ${describeStyle(ruleStyle)} (rule id ${rule.id}).`, {
      focusSheetId: sheet.id,
      data: { ruleId: rule.id },
    });
  },

  remove_conditional_formatting(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const ruleId = str(input, "rule_id");
    const rangeText = str(input, "range");
    const before = sheet.conditionalFormats.length;
    if (ruleId && ruleId !== "all") {
      sheet.conditionalFormats = sheet.conditionalFormats.filter((r) => r.id !== ruleId);
    } else if (rangeText) {
      const range = requireRange(sheet, rangeText);
      sheet.conditionalFormats = sheet.conditionalFormats.filter((r) => {
        const rr = parseSheetRange(sheet, r.range);
        return !rr || !rangesOverlap(rr, range);
      });
    } else {
      sheet.conditionalFormats = [];
    }
    const removed = before - sheet.conditionalFormats.length;
    return done(replaceSheet(workbook, sheet), `Removed ${plural(removed, "conditional formatting rule")} from "${sheet.name}".`, { focusSheetId: sheet.id });
  },

  resize_columns(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const columnsText = str(input, "columns") ?? "all";
    const used = usedRange(sheet);
    const cols =
      columnsText === "all"
        ? { c1: 0, c2: Math.max(0, used?.c2 ?? 0) }
        : columnsOf(columnsText.includes(":") ? columnsText : `${columnsText}:${columnsText}`);
    if (!cols) throw new OperationError(`"${columnsText}" is not a valid column range like "A:D".`);
    const width = num(input, "width");
    const calc = createCalculator(workbook);
    const lastRow = Math.min(used?.r2 ?? 0, 5000);
    const results: string[] = [];
    for (let col = cols.c1; col <= cols.c2; col++) {
      let next: number;
      if (width !== undefined) {
        next = Math.min(800, Math.max(24, Math.round(width)));
      } else {
        next = 48;
        for (let row = 0; row <= lastRow; row++) {
          const text = displayText(sheet, row, col, calc);
          if (!text) continue;
          if (sheet.merges.some((m) => {
            const r = parseSheetRange(sheet, m);
            return r && rangeContains(r, row, col) && r.c2 > r.c1;
          })) continue;
          next = Math.max(next, measureWidth(text, effectiveStyle(sheet, row, col)));
        }
        next = Math.min(next, num(input, "max_width", 420)!);
      }
      sheet.colWidths[String(col)] = next;
      results.push(`${colToLetters(col)}=${next}px`);
    }
    return done(replaceSheet(workbook, sheet), `Resized ${plural(cols.c2 - cols.c1 + 1, "column")} on "${sheet.name}"${width === undefined ? " to fit their content" : ""}: ${results.slice(0, 12).join(", ")}${results.length > 12 ? ", …" : ""}.`, { focusSheetId: sheet.id });
  },

  resize_rows(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const rowsText = str(input, "rows", true)!;
    const match = /^(\d+)(?::(\d+))?$/.exec(rowsText.trim());
    const used = usedRange(sheet);
    const r1 = rowsText === "all" ? 0 : match ? Number(match[1]) - 1 : -1;
    const r2 = rowsText === "all" ? used?.r2 ?? 0 : match ? Number(match[2] ?? match[1]) - 1 : -1;
    if (r1 < 0 || r2 < r1) throw new OperationError(`"${rowsText}" is not a valid row range like "1:5".`);
    if (r2 - r1 > 20_000) throw new OperationError("Resize at most 20,000 rows at a time.");
    const height = num(input, "height");
    for (let row = r1; row <= r2; row++) {
      if (height !== undefined) {
        sheet.rowHeights[String(row)] = Math.min(400, Math.max(14, Math.round(height)));
      } else {
        let max = DEFAULT_ROW_HEIGHT;
        for (let col = 0; col <= (used?.c2 ?? 0); col++) {
          const style = effectiveStyle(sheet, row, col);
          const size = style?.fontSize ?? 11;
          const text = cellText(getCell(sheet, row, col)?.v);
          const width = sheet.colWidths[String(col)] ?? DEFAULT_COL_WIDTH;
          const lines = style?.wrap ? Math.max(1, Math.ceil(measureWidth(text, style) / width)) : Math.max(1, text.split("\n").length);
          max = Math.max(max, Math.round(lines * size * 1.6 + 8));
        }
        sheet.rowHeights[String(row)] = Math.min(400, max);
      }
    }
    return done(replaceSheet(workbook, sheet), `Set the height of rows ${r1 + 1}–${r2 + 1} on "${sheet.name}"${height !== undefined ? ` to ${height}px` : " to fit their content"}.`, { focusSheetId: sheet.id });
  },

  merge_cells(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const range = requireRange(sheet, str(input, "range", true));
    if (rangeSize(range) < 2) throw new OperationError("Select at least two cells to merge.");
    const others: string[] = [];
    for (let row = range.r1; row <= range.r2; row++) {
      for (let col = range.c1; col <= range.c2; col++) {
        if (row === range.r1 && col === range.c1) continue;
        const cell = getCell(sheet, row, col);
        if (cell && (!isBlank(cell.v) || cell.f)) others.push(toA1(row, col));
      }
    }
    if (others.length && !bool(input, "discard_other_values")) {
      throw new OperationError(`Merging ${rangeToA1(range)} would delete values in ${others.slice(0, 8).join(", ")}${others.length > 8 ? "…" : ""}. Only the top-left value is kept. Confirm with the user, then retry with discard_other_values: true.`);
    }
    for (const cellRef of others) {
      const p = parseA1(cellRef)!;
      putCell(sheet, p.row, p.col, { s: getCell(sheet, p.row, p.col)?.s });
    }
    sheet.merges = sheet.merges.filter((m) => {
      const r = parseSheetRange(sheet, m);
      return !r || !rangesOverlap(r, range);
    });
    sheet.merges.push(rangeToA1(range));
    const center = bool(input, "center", true);
    if (center) {
      const cell = getCell(sheet, range.r1, range.c1) ?? {};
      putCell(sheet, range.r1, range.c1, { ...cell, s: mergeStyle(cell.s, { hAlign: "center", vAlign: "middle" }) });
    }
    return done(replaceSheet(workbook, sheet), `Merged ${rangeToA1(range)} on "${sheet.name}"${others.length ? ` (removed ${plural(others.length, "other value")})` : ""}.`, {
      structural: true,
      focusSheetId: sheet.id,
    });
  },

  unmerge_cells(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const range = requireRange(sheet, str(input, "range") ?? "all");
    const before = sheet.merges.length;
    sheet.merges = sheet.merges.filter((m) => {
      const r = parseSheetRange(sheet, m);
      return !r || !rangesOverlap(r, range);
    });
    return done(replaceSheet(workbook, sheet), `Unmerged ${plural(before - sheet.merges.length, "merged range")} in ${rangeToA1(range)} on "${sheet.name}".`, { focusSheetId: sheet.id });
  },

  freeze_panes(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const rows = Math.max(0, Math.min(50, Math.floor(num(input, "rows", 0)!)));
    const cols = Math.max(0, Math.min(20, Math.floor(num(input, "cols", 0)!)));
    sheet.freeze = { rows, cols };
    const text = rows || cols ? `Froze ${rows ? plural(rows, "row") : ""}${rows && cols ? " and " : ""}${cols ? plural(cols, "column") : ""}` : "Removed frozen panes";
    return done(replaceSheet(workbook, sheet), `${text} on "${sheet.name}".`, { focusSheetId: sheet.id });
  },

  create_sheet(workbook, input, ctx) {
    const wanted = str(input, "name") ?? `Sheet${workbook.sheets.length + 1}`;
    validSheetName(wanted);
    const name = uniqueSheetName(workbook, wanted);
    const sheet = createSheet(ctx.newId(), name);
    const headers = arr(input, "headers");
    const rows = arr(input, "rows").filter(Array.isArray) as unknown[][];
    headers.forEach((h, col) => putCell(sheet, 0, col, { v: cellText(h as CellValue) }));
    rows.forEach((values, i) => values.forEach((raw, col) => putCell(sheet, i + (headers.length ? 1 : 0), col, parseInputValue(raw))));
    let next: Workbook = { ...workbook, sheets: [...workbook.sheets, sheet], activeSheetId: sheet.id };
    let note = "";
    const templateName = str(input, "template");
    if (templateName) {
      const { template } = resolveTemplate(next, { template: templateName }, "template", ctx);
      const applied = applyTemplateToSheet(next, sheet, template, { rearrange: !headers.length, headerRow: template.headerRow, ctx });
      next = applied.workbook;
      note = ` using template "${template.name}"`;
    }
    return done(next, `Created sheet "${name}"${headers.length ? ` with ${plural(headers.length, "column")}` : ""}${rows.length ? ` and ${plural(rows.length, "row")}` : ""}${note}.`, {
      structural: true,
      focusSheetId: sheet.id,
    });
  },

  duplicate_sheet(workbook, input, ctx) {
    const source = requireSheet(workbook, str(input, "sheet"));
    const wanted = str(input, "new_name") ?? `${source.name} copy`;
    validSheetName(wanted);
    const name = uniqueSheetName(workbook, wanted);
    const copy: Sheet = {
      ...JSON.parse(JSON.stringify(source)),
      id: ctx.newId(),
      name,
    };
    copy.conditionalFormats = copy.conditionalFormats.map((r) => ({ ...r, id: ctx.newId() }));
    copy.validations = copy.validations.map((r) => ({ ...r, id: ctx.newId() }));
    const index = workbook.sheets.findIndex((s) => s.id === source.id);
    const sheets = [...workbook.sheets];
    sheets.splice(index + 1, 0, copy);
    return done({ ...workbook, sheets, activeSheetId: copy.id }, `Duplicated "${source.name}" as "${name}" (values, formulas and formatting).`, {
      structural: true,
      focusSheetId: copy.id,
    });
  },

  rename_sheet(workbook, input) {
    const sheet = requireSheet(workbook, str(input, "sheet"));
    const wanted = str(input, "new_name", true)!.trim();
    validSheetName(wanted);
    const name = uniqueSheetName(workbook, wanted, sheet.id);
    const oldName = sheet.name;
    const sheets = workbook.sheets.map((s) => {
      const cells: Record<string, Cell> = {};
      let changed = false;
      for (const [key, cell] of Object.entries(s.cells)) {
        if (cell.f) {
          const f = renameSheetInFormula(cell.f, oldName, name);
          if (f !== cell.f) {
            cells[key] = { ...cell, f };
            changed = true;
            continue;
          }
        }
        cells[key] = cell;
      }
      const base = changed ? { ...s, cells } : s;
      return s.id === sheet.id ? { ...base, name } : base;
    });
    return done({ ...workbook, sheets }, `Renamed sheet "${oldName}" to "${name}" and updated formulas that refer to it.`, { focusSheetId: sheet.id });
  },

  delete_sheet(workbook, input) {
    const sheet = requireSheet(workbook, str(input, "sheet", true));
    if (workbook.sheets.length === 1) throw new OperationError("A workbook needs at least one sheet.");
    const sheets = workbook.sheets.filter((s) => s.id !== sheet.id);
    const activeSheetId = workbook.activeSheetId === sheet.id ? sheets[0].id : workbook.activeSheetId;
    return done({ ...workbook, sheets, activeSheetId }, `Deleted sheet "${sheet.name}". Formulas that referred to it now show #REF!.`, {
      structural: true,
      focusSheetId: activeSheetId,
    });
  },

  insert_rows(workbook, input) {
    const sheet = requireSheet(workbook, str(input, "sheet"));
    const before = Math.floor(num(input, "before_row", 0)!);
    const count = Math.floor(num(input, "count", 1)!);
    if (before < 1 || count < 1 || count > 10_000) throw new OperationError('"before_row" must be ≥ 1 and "count" between 1 and 10,000.');
    const next = shiftSheetStructure(workbook, sheet.id, "row", before - 1, count);
    return done(next, `Inserted ${plural(count, "row")} above row ${before} on "${sheet.name}".`, { structural: true, focusSheetId: sheet.id });
  },

  delete_rows(workbook, input) {
    const sheet = requireSheet(workbook, str(input, "sheet"));
    const rowsText = str(input, "rows", true)!;
    const blocks = parseIndexBlocks(rowsText, "row");
    let next = workbook;
    let total = 0;
    for (const block of blocks.sort((a, b) => b.start - a.start)) {
      next = shiftSheetStructure(next, sheet.id, "row", block.start, -block.count);
      total += block.count;
    }
    return done(next, `Deleted ${plural(total, "row")} (${rowsText}) from "${sheet.name}".`, { structural: true, focusSheetId: sheet.id });
  },

  insert_columns(workbook, input) {
    const sheet = requireSheet(workbook, str(input, "sheet"));
    const before = lettersToCol(str(input, "before_column", true)!);
    const count = Math.floor(num(input, "count", 1)!);
    if (before < 0 || count < 1 || count > 200) throw new OperationError('"before_column" must be a column letter and "count" between 1 and 200.');
    const next = shiftSheetStructure(workbook, sheet.id, "col", before, count);
    return done(next, `Inserted ${plural(count, "column")} before column ${colToLetters(before)} on "${sheet.name}".`, { structural: true, focusSheetId: sheet.id });
  },

  delete_columns(workbook, input) {
    const sheet = requireSheet(workbook, str(input, "sheet"));
    const columnsText = str(input, "columns", true)!;
    const blocks = parseIndexBlocks(columnsText, "col");
    let next = workbook;
    for (const block of blocks.sort((a, b) => b.start - a.start)) {
      next = shiftSheetStructure(next, sheet.id, "col", block.start, -block.count);
    }
    return done(next, `Deleted column(s) ${columnsText} from "${sheet.name}".`, { structural: true, focusSheetId: sheet.id });
  },

  sort_range(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const headerRow = num(input, "header_row") ?? detectHeaderRow(sheet);
    const used = usedRange(sheet);
    if (!used) throw new OperationError(`Sheet "${sheet.name}" is empty.`);
    const range = str(input, "range")
      ? requireRange(sheet, str(input, "range"))
      : { r1: headerRow, c1: used.c1, r2: used.r2, c2: used.c2 };
    // Keep "Total" rows at the bottom of the data where they are, unless a range was given.
    if (!str(input, "range")) {
      const labelCalc = createCalculator(workbook);
      while (range.r2 > range.r1) {
        let label: FormulaValue = null;
        for (let col = range.c1; col <= range.c2 && (label === null || label === ""); col++) {
          label = computedValue(sheet, range.r2, col, labelCalc);
        }
        if (!isTotalLabel(label)) break;
        range.r2--;
      }
    }
    if (range.r1 > range.r2) throw new OperationError(`Sheet "${sheet.name}" has no data rows below the header to sort.`);
    const keys = arr(input, "keys")
      .filter((k): k is Input => !!k && typeof k === "object")
      .map((k) => {
        const column = String(k.column ?? "");
        const col = resolveColumn(sheet, column, headerRow);
        if (col < 0) throw new OperationError(`Sort column "${column}" was not found on "${sheet.name}".`);
        const customOrder = Array.isArray(k.custom_order)
          ? k.custom_order.map((v) => String(v).trim().toLowerCase()).filter(Boolean)
          : [];
        return { col, desc: String(k.order ?? "asc").toLowerCase().startsWith("desc"), customOrder };
      });
    if (!keys.length) throw new OperationError('Provide "keys", e.g. [{"column": "Revenue", "order": "desc"}].');

    // Merged cells inside the sorted rows move with their rows: rows joined by a
    // vertical merge are sorted as one block. Only merges that cross the edge of
    // the sorted area block the sort, because moving them would split the merge.
    const merges = sheet.merges
      .map((a1) => ({ a1, r: parseSheetRange(sheet, a1) }))
      .filter((m): m is { a1: string; r: RangeRef } => !!m.r && rangesOverlap(m.r, range));
    for (const m of merges) {
      if (m.r.r1 < range.r1 || m.r.r2 > range.r2 || m.r.c1 < range.c1 || m.r.c2 > range.c2) {
        throw new OperationError(`Merged cells ${m.a1} cross the edge of the rows being sorted on "${sheet.name}"; unmerge them or sort a range that contains the whole merge.`);
      }
    }
    const spans = merges.filter((m) => m.r.r2 > m.r.r1).map((m) => m.r).sort((a, b) => a.r1 - b.r1);
    const blocks: Array<{ start: number; end: number }> = [];
    let cursor = range.r1;
    while (cursor <= range.r2) {
      let end = cursor;
      for (const span of spans) if (span.r1 <= end && span.r2 > end && span.r1 >= cursor) end = span.r2;
      blocks.push({ start: cursor, end });
      cursor = end + 1;
    }

    const calc = createCalculator(workbook);
    const keyed = blocks.map((block) => ({
      block,
      keys: keys.map((k) => {
        for (let row = block.start; row <= block.end; row++) {
          const value = computedValue(sheet, row, k.col, calc);
          if (value !== null && value !== "") return value;
        }
        return null;
      }),
    }));
    // Read each key column once: its date order, comparable values, and whether
    // it is a number column, in which placeholders such as "N/A" or "-" go last.
    const columns = keys.map((_key, i) => {
      const raw = keyed.map((entry) => entry.keys[i]);
      const dateOrder = detectDateOrder(raw);
      const values = raw.map((value) => (value === null || value === "" ? null : sortableValue(value, dateOrder)));
      const filled = values.filter((value) => value !== null && value !== "");
      const numbers = filled.filter((value) => typeof value === "number").length;
      return { values, numeric: numbers > 0 && numbers >= filled.length * 0.5 };
    });
    const indexOf = new Map(keyed.map((entry, index) => [entry, index]));
    // 0: a value, 1: a placeholder in a number column, 2: blank. Higher ranks always go last.
    const rankOf = (value: FormulaValue, numeric: boolean) =>
      value === null || value === "" ? 2 : numeric && typeof value !== "number" ? 1 : 0;
    keyed.sort((a, b) => {
      for (let i = 0; i < keys.length; i++) {
        const key = keys[i];
        const av = a.keys[i];
        const bv = b.keys[i];
        const sa = columns[i].values[indexOf.get(a)!];
        const sb = columns[i].values[indexOf.get(b)!];
        // Blanks, and text placeholders in number columns, go last whichever direction.
        const rankA = key.customOrder.length ? rankOf(sa, false) : rankOf(sa, columns[i].numeric);
        const rankB = key.customOrder.length ? rankOf(sb, false) : rankOf(sb, columns[i].numeric);
        if (rankA !== rankB) return rankA - rankB;
        if (rankA === 2) continue;
        let cmp = 0;
        if (key.customOrder.length) {
          const rank = (v: FormulaValue) => {
            const index = key.customOrder.indexOf(formatFormulaValue(v).trim().toLowerCase());
            return index < 0 ? key.customOrder.length : index;
          };
          cmp = rank(av) - rank(bv);
        }
        if (cmp === 0) cmp = compareValues(sa, sb);
        if (cmp !== 0) return key.desc ? -cmp : cmp;
      }
      return a.block.start - b.block.start;
    });

    // Old row -> new row for every row in the sorted area.
    const newRowOf = new Map<number, number>();
    let target = range.r1;
    for (const { block } of keyed) {
      for (let row = block.start; row <= block.end; row++) newRowOf.set(row, target++);
    }
    const snapshot: Record<string, Cell | undefined> = {};
    for (let row = range.r1; row <= range.r2; row++) {
      for (let col = range.c1; col <= range.c2; col++) snapshot[toA1(row, col)] = getCell(sheet, row, col);
    }
    for (const [oldRow, newRow] of newRowOf) {
      for (let col = range.c1; col <= range.c2; col++) {
        const cell = snapshot[toA1(oldRow, col)];
        const moved = cell?.f ? { ...cell, f: translateFormula(cell.f, newRow - oldRow, 0) } : cell;
        putCell(sheet, newRow, col, moved);
      }
    }
    if (merges.length) {
      const moved = new Set(merges.map((m) => m.a1));
      sheet.merges = [
        ...sheet.merges.filter((a1) => !moved.has(a1)),
        ...merges.map((m) => {
          const shift = newRowOf.get(m.r.r1)! - m.r.r1;
          return rangeToA1({ ...m.r, r1: m.r.r1 + shift, r2: m.r.r2 + shift });
        }),
      ];
    }
    // Row heights follow their rows when the whole width of the data is sorted.
    if (range.c1 <= used.c1 && range.c2 >= used.c2) {
      const heights = { ...sheet.rowHeights };
      for (const [oldRow] of newRowOf) delete heights[String(oldRow)];
      for (const [oldRow, newRow] of newRowOf) {
        const height = sheet.rowHeights[String(oldRow)];
        if (height !== undefined) heights[String(newRow)] = height;
      }
      sheet.rowHeights = heights;
    }
    const desc = keys
      .map((k) => `${colToLetters(k.col)} ${k.customOrder.length ? "in the requested order" : k.desc ? "descending" : "ascending"}`)
      .join(", then ");
    return done(replaceSheet(workbook, sheet), `Sorted ${rangeToA1(range)} on "${sheet.name}" by ${desc}.`, { structural: true, focusSheetId: sheet.id });
  },

  set_filter(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const headerRow = num(input, "header_row") ?? detectHeaderRow(sheet);
    const conditions: FilterCondition[] = arr(input, "conditions")
      .filter((c): c is Input => !!c && typeof c === "object")
      .map((c) => {
        const column = String(c.column ?? "");
        const col = resolveColumn(sheet, column, headerRow);
        if (col < 0) throw new OperationError(`Filter column "${column}" was not found.`);
        const values = Array.isArray(c.values) ? c.values.map(String) : undefined;
        const kind = (c.kind as ConditionKind) ?? (values ? "equals" : "contains");
        if (!CONDITION_KINDS.includes(kind)) throw new OperationError(`Unknown filter kind "${String(c.kind)}".`);
        return {
          column: colToLetters(col),
          kind,
          value: typeof c.value === "number" || typeof c.value === "string" ? c.value : undefined,
          value2: typeof c.value2 === "number" || typeof c.value2 === "string" ? c.value2 : undefined,
          values,
        };
      });
    if (!conditions.length) throw new OperationError("Provide at least one filter condition.");
    sheet.filter = { headerRow, conditions };
    return done(replaceSheet(workbook, sheet), `Filtered "${sheet.name}" below row ${headerRow}: ${conditions.map((c) => `${c.column} ${c.kind} ${c.values ? c.values.join("/") : c.value ?? ""}`.trim()).join("; ")}. Hidden rows are not deleted.`, { focusSheetId: sheet.id });
  },

  clear_filter(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    sheet.filter = null;
    return done(replaceSheet(workbook, sheet), `Cleared the filter on "${sheet.name}"; all rows are visible.`, { focusSheetId: sheet.id });
  },

  copy_range(workbook, input) {
    const source = requireSheet(workbook, str(input, "from_sheet") ?? str(input, "sheet"));
    const range = requireRange(source, str(input, "from_range", true));
    ensureSize(range);
    const targetSheet = requireSheet(workbook, str(input, "to_sheet") ?? source.name);
    const start = parseA1(str(input, "to_cell", true)!);
    if (!start) throw new OperationError('"to_cell" must be a cell like "A1".');
    const mode = str(input, "mode") === "move" ? "move" : "copy";
    const what = str(input, "what") ?? "all";
    const calc = createCalculator(workbook);
    const buffer: Array<{ dr: number; dc: number; cell: Cell | undefined; value: FormulaValue }> = [];
    for (let row = range.r1; row <= range.r2; row++) {
      for (let col = range.c1; col <= range.c2; col++) {
        buffer.push({ dr: row - range.r1, dc: col - range.c1, cell: getCell(source, row, col), value: computedValue(source, row, col, calc) });
      }
    }
    let next = workbook;
    if (mode === "move") {
      const src = editableSheet(source);
      for (let row = range.r1; row <= range.r2; row++) for (let col = range.c1; col <= range.c2; col++) putCell(src, row, col, undefined);
      next = replaceSheet(next, src);
    }
    const target = editableSheet(findSheet(next, targetSheet.id)!);
    let overwritten = 0;
    for (const item of buffer) {
      const row = start.row + item.dr;
      const col = start.col + item.dc;
      if (row >= MAX_ROWS || col >= MAX_COLS) continue;
      const existing = getCell(target, row, col);
      if (existing && (!isBlank(existing.v) || existing.f) && !(mode === "move" && target.id === source.id && rangeContains(range, row, col))) overwritten++;
      const cell = item.cell;
      if (what === "formats") {
        putCell(target, row, col, { ...(existing ?? {}), s: cell?.s });
      } else if (what === "values") {
        const value = isFormulaError(item.value) ? item.value.error : (item.value as CellValue);
        putCell(target, row, col, { v: value ?? undefined, s: existing?.s });
      } else if (cell) {
        const f = cell.f ? translateFormula(cell.f, row - (range.r1 + item.dr), col - (range.c1 + item.dc)) : undefined;
        putCell(target, row, col, { ...cell, f });
      } else {
        putCell(target, row, col, undefined);
      }
    }
    next = replaceSheet(next, target);
    const dest = `${target.name}!${toA1(start.row, start.col)}`;
    return done(next, `${mode === "move" ? "Moved" : "Copied"} ${what === "all" ? "" : `${what} of `}${source.name}!${rangeToA1(range)} to ${dest}${overwritten ? ` (replaced ${plural(overwritten, "existing value")})` : ""}.`, {
      structural: true,
      focusSheetId: target.id,
    });
  },

  clean_data(workbook, input) {
    let { sheet } = sheetEdit(workbook, input);
    const headerRow = num(input, "header_row") ?? detectHeaderRow(sheet);
    const used = usedRange(sheet);
    if (!used) throw new OperationError(`Sheet "${sheet.name}" is empty.`);
    const steps = arr(input, "operations").filter((o): o is Input => !!o && typeof o === "object");
    if (!steps.length) throw new OperationError('Provide "operations".');
    const report: string[] = [];
    let next = workbook;
    const columnsFor = (step: Input) => {
      const list = Array.isArray(step.columns) ? step.columns.map(String) : [];
      if (!list.length) return Array.from({ length: used.c2 - used.c1 + 1 }, (_, i) => used.c1 + i);
      return list.map((c) => {
        const col = resolveColumn(sheet, c, headerRow);
        if (col < 0) throw new OperationError(`Column "${c}" was not found.`);
        return col;
      });
    };
    for (const step of steps) {
      const type = String(step.type ?? "");
      const lastRow = usedRange(sheet)?.r2 ?? used.r2;
      if (type === "remove_duplicate_rows" || type === "remove_empty_rows") {
        const cols = columnsFor(step);
        const seen = new Set<string>();
        const remove: number[] = [];
        for (let row = headerRow; row <= lastRow; row++) {
          const values = cols.map((col) => cellText(getCell(sheet, row, col)?.v).trim().toLowerCase());
          const allCols = [];
          for (let c = used.c1; c <= used.c2; c++) allCols.push(cellText(getCell(sheet, row, c)?.v).trim() || (getCell(sheet, row, c)?.f ?? ""));
          if (type === "remove_empty_rows") {
            if (allCols.every((v) => !v)) remove.push(row);
            continue;
          }
          if (values.every((v) => !v)) continue;
          const key = values.join("\u0001");
          if (seen.has(key)) remove.push(row);
          else seen.add(key);
        }
        next = replaceSheet(next, sheet);
        for (const block of toBlocks(remove).reverse()) next = shiftSheetStructure(next, sheet.id, "row", block.start, -block.count);
        sheet = editableSheet(findSheet(next, sheet.id)!);
        report.push(type === "remove_duplicate_rows" ? `removed ${plural(remove.length, "duplicate row")}` : `removed ${plural(remove.length, "empty row")}`);
        continue;
      }
      const cols = columnsFor(step);
      let changed = 0;
      for (let row = headerRow; row <= lastRow; row++) {
        for (const col of cols) {
          const cell = getCell(sheet, row, col);
          if (cell?.f) continue;
          const value = cell?.v;
          let nextValue: CellValue | undefined = value;
          if (type === "fill_blanks") {
            if (isBlank(value)) nextValue = parseInputValue(step.value ?? "").v ?? "";
          } else if (typeof value === "string") {
            switch (type) {
              case "trim": nextValue = value.trim(); break;
              case "collapse_spaces": nextValue = value.replace(/\s+/g, " ").trim(); break;
              case "upper": nextValue = value.toUpperCase(); break;
              case "lower": nextValue = value.toLowerCase(); break;
              case "title": nextValue = titleCase(value); break;
              case "phone": nextValue = phoneFormat(value, typeof step.pattern === "string" ? step.pattern : undefined) ?? value; break;
              case "to_number": nextValue = parseNumberString(value) ?? value; break;
              case "to_date": nextValue = parseDateString(value, (step.date_order as "DMY" | "MDY") ?? "auto") ?? value; break;
              case "replace": {
                const find = String(step.find ?? "");
                if (find) nextValue = value.split(find).join(String(step.replace_with ?? ""));
                break;
              }
              default: throw new OperationError(`Unknown cleaning operation "${type}".`);
            }
          } else if (typeof value === "number" && type === "phone") {
            nextValue = phoneFormat(String(value), typeof step.pattern === "string" ? step.pattern : undefined) ?? value;
          }
          if (nextValue !== value) {
            let s = cell?.s;
            if (type === "to_date" && typeof nextValue === "number") s = mergeStyle(s, { numFmt: resolveNumberFormat(typeof step.num_fmt === "string" ? step.num_fmt : "yyyy-mm-dd") });
            putCell(sheet, row, col, { ...(cell ?? {}), v: nextValue, s });
            changed++;
          }
        }
      }
      report.push(`${type}: ${plural(changed, "cell")} changed`);
    }
    next = replaceSheet(next, sheet);
    return done(next, `Cleaned "${sheet.name}": ${report.join("; ")}.`, { structural: true, focusSheetId: sheet.id });
  },

  generate_formula(workbook, input) {
    const sheet = requireSheet(workbook, str(input, "sheet"));
    const formulaText = str(input, "formula", true)!;
    const formula = formulaText.startsWith("=") ? formulaText : `=${formulaText}`;
    const check = validateFormula(formula);
    if (!check.ok) throw new OperationError(`Formula is invalid: ${check.error}`);
    const at = parseA1(str(input, "cell") ?? "A1") ?? { row: 0, col: 0 };
    const value = createCalculator(workbook).evaluate(sheet.id, formula, at);
    return readOnly(workbook, `Tested ${formula}`, { formula, result: formatFormulaValue(value), isError: isFormulaError(value) });
  },

  apply_formula(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const range = requireRange(sheet, str(input, "range", true));
    ensureSize(range);
    const formulaText = str(input, "formula", true)!;
    const formula = formulaText.startsWith("=") ? formulaText : `=${formulaText}`;
    const check = validateFormula(formula);
    if (!check.ok) throw new OperationError(`Formula is invalid: ${check.error}`);
    const occupied: string[] = [];
    for (let row = range.r1; row <= range.r2; row++) {
      for (let col = range.c1; col <= range.c2; col++) {
        const cell = getCell(sheet, row, col);
        if (cell && !isBlank(cell.v) && !cell.f) occupied.push(toA1(row, col));
      }
    }
    if (occupied.length && !bool(input, "overwrite")) {
      throw new OperationError(`${rangeToA1(range)} already has values in ${occupied.slice(0, 8).join(", ")}${occupied.length > 8 ? "…" : ""}. Use an empty column, or confirm with the user and retry with overwrite: true.`);
    }
    for (let row = range.r1; row <= range.r2; row++) {
      for (let col = range.c1; col <= range.c2; col++) {
        const f = translateFormula(formula, row - range.r1, col - range.c1);
        putCell(sheet, row, col, { s: getCell(sheet, row, col)?.s, f });
      }
    }
    const updated = replaceSheet(workbook, sheet);
    const calc = createCalculator(updated);
    const sample = formatFormulaValue(calc.getValue(sheet.id, range.r1, range.c1));
    const errors = [];
    for (let row = range.r1; row <= Math.min(range.r2, range.r1 + 500); row++) {
      for (let col = range.c1; col <= range.c2; col++) {
        const v = calc.getValue(sheet.id, row, col);
        if (isFormulaError(v)) errors.push(`${toA1(row, col)}=${v.error}`);
      }
    }
    return done(updated, `Applied ${formula} to ${rangeToA1(range)} on "${sheet.name}" (${toA1(range.r1, range.c1)} = ${sample})${errors.length ? `; ${plural(errors.length, "cell")} returned errors, e.g. ${errors.slice(0, 3).join(", ")}` : ""}.`, {
      structural: occupied.length > 0 || rangeSize(range) > 50,
      focusSheetId: sheet.id,
    });
  },

  create_summary_table(workbook, input, ctx) {
    const source = requireSheet(workbook, str(input, "source_sheet") ?? str(input, "sheet"));
    const headerRow = num(input, "header_row") ?? detectHeaderRow(source);
    const used = usedRange(source);
    if (!used || used.r2 < headerRow) throw new OperationError(`Sheet "${source.name}" has no data rows.`);
    const groupInput = str(input, "group_by", true)!;
    const groupCol = resolveColumn(source, groupInput, headerRow);
    if (groupCol < 0) throw new OperationError(`Column "${groupInput}" was not found.`);
    const aggregates = arr(input, "aggregates")
      .filter((a): a is Input => !!a && typeof a === "object")
      .map((a) => {
        const fn = String(a.function ?? "sum").toLowerCase();
        if (!["sum", "count", "average", "min", "max"].includes(fn)) throw new OperationError(`Unsupported aggregate "${fn}".`);
        const label = typeof a.label === "string" ? a.label : undefined;
        if (a.column === undefined || a.column === null || a.column === "") {
          // Counting needs no value column. For other functions, never fall back to the
          // grouping column (summing text gives 0): use the column the label names, else
          // the first numeric column.
          if (fn === "count") return { fn, col: groupCol, label };
          const col = summaryValueColumn(source, headerRow, groupCol, label);
          if (col < 0) throw new OperationError(`Say which column to ${fn === "average" ? "average" : fn === "sum" ? "add up" : `take the ${fn} of`} (the "column" of the aggregate).`);
          return { fn, col, label };
        }
        const column = String(a.column);
        const col = resolveColumn(source, column, headerRow);
        if (col < 0) throw new OperationError(`Column "${column}" was not found.`);
        return { fn, col, label };
      });
    if (!aggregates.length) aggregates.push({ fn: "count", col: groupCol, label: "Count" });

    const calc = createCalculator(workbook);
    const groups: string[] = [];
    const seen = new Set<string>();
    for (let row = headerRow; row <= used.r2; row++) {
      const value = computedValue(source, row, groupCol, calc);
      const text = isFormulaError(value) ? "" : formatFormulaValue(value).trim();
      if (!text || seen.has(text.toLowerCase())) continue;
      seen.add(text.toLowerCase());
      groups.push(text);
    }
    if (groups.length > 5000) throw new OperationError(`"${groupInput}" has ${groups.length} distinct values; choose a column with fewer categories.`);
    groups.sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));

    const targetName = uniqueSheetName(workbook, str(input, "target_sheet") ?? `Summary by ${cellText(getCell(source, headerRow - 1, groupCol)?.v) || colToLetters(groupCol)}`.slice(0, 60));
    validSheetName(targetName);
    const sheet = createSheet(ctx.newId(), targetName);
    const src = quoteSheet(source.name);
    // Whole-column references keep the summary correct as rows are added.
    const colRange = (col: number) => `${src}!$${colToLetters(col)}:$${colToLetters(col)}`;
    const groupHeader = cellText(getCell(source, headerRow - 1, groupCol)?.v) || colToLetters(groupCol);
    putCell(sheet, 0, 0, { v: groupHeader, s: HEADER_STYLE });
    aggregates.forEach((a, i) => {
      const name = cellText(getCell(source, headerRow - 1, a.col)?.v) || colToLetters(a.col);
      const label = a.label ?? (a.fn === "count" ? "Count" : `${a.fn[0].toUpperCase()}${a.fn.slice(1)} of ${name}`);
      putCell(sheet, 0, i + 1, { v: label, s: HEADER_STYLE });
    });
    groups.forEach((group, g) => {
      const row = g + 1;
      const asNumber = Number(group);
      putCell(sheet, row, 0, { v: group !== "" && Number.isFinite(asNumber) && String(asNumber) === group ? asNumber : group });
      aggregates.forEach((a, i) => {
        const crit = `$A${row + 1}`;
        let f: string;
        switch (a.fn) {
          case "count": f = `=COUNTIF(${colRange(groupCol)},${crit})`; break;
          case "average": f = `=IFERROR(AVERAGEIF(${colRange(groupCol)},${crit},${colRange(a.col)}),0)`; break;
          case "min": f = `=MINIFS(${colRange(a.col)},${colRange(groupCol)},${crit})`; break;
          case "max": f = `=MAXIFS(${colRange(a.col)},${colRange(groupCol)},${crit})`; break;
          default: f = `=SUMIF(${colRange(groupCol)},${crit},${colRange(a.col)})`;
        }
        const numFmt = a.fn === "count" ? "#,##0" : effectiveStyle(source, headerRow, a.col)?.numFmt;
        putCell(sheet, row, i + 1, { f, s: numFmt ? { numFmt } : undefined });
      });
    });
    const totalRow = groups.length + 1;
    putCell(sheet, totalRow, 0, { v: "Total", s: { ...(PRESETS.total as CellStyle) } });
    aggregates.forEach((a, i) => {
      const letter = colToLetters(i + 1);
      const f =
        a.fn === "average" ? `=IFERROR(AVERAGE(${colRange(a.col)}),0)` :
        a.fn === "min" ? `=MIN(${letter}2:${letter}${totalRow})` :
        a.fn === "max" ? `=MAX(${letter}2:${letter}${totalRow})` :
        `=SUM(${letter}2:${letter}${totalRow})`;
      const numFmt = sheet.cells[`${letter}2`]?.s?.numFmt;
      putCell(sheet, totalRow, i + 1, { f, s: { ...(PRESETS.total as CellStyle), ...(numFmt ? { numFmt } : {}) } });
    });
    sheet.freeze = { rows: 1, cols: 0 };
    sheet.rowHeights["0"] = 32;
    sheet.colWidths["0"] = Math.max(140, Math.min(320, Math.max(...groups.map((g) => g.length), groupHeader.length) * 8 + 24));
    aggregates.forEach((_, i) => (sheet.colWidths[String(i + 1)] = 150));
    if (groups.length > 1) {
      sheet.banding = { headerRow: 1, firstColumn: "A", lastColumn: colToLetters(aggregates.length), evenFill: "#F2F6FC", oddFill: "#FFFFFF" };
    }
    const next: Workbook = { ...workbook, sheets: [...workbook.sheets, sheet], activeSheetId: sheet.id };
    return done(next, `Created summary sheet "${targetName}" with ${plural(groups.length, "group")} of "${groupHeader}" and live formulas (${aggregates.map((a) => a.fn).join(", ")}) plus a total row.`, {
      structural: true,
      focusSheetId: sheet.id,
    });
  },

  apply_data_validation(workbook, input, ctx) {
    const { sheet } = sheetEdit(workbook, input);
    const range = requireRange(sheet, str(input, "range", true));
    const type = str(input, "type", true) as ValidationRule["type"];
    if (!["list", "wholeNumber", "decimal", "date", "textLength"].includes(type)) throw new OperationError(`Unknown validation type "${type}".`);
    const values = arr(input, "values").map((v) => cellText(v as CellValue)).filter(Boolean);
    if (type === "list" && !values.length) throw new OperationError('A list validation needs "values".');
    const rule: ValidationRule = {
      id: ctx.newId(),
      range: rangeToA1(range),
      type,
      values: type === "list" ? values.slice(0, 500) : undefined,
      min: num(input, "min"),
      max: num(input, "max"),
      strict: bool(input, "strict", true),
      message: str(input, "message")?.slice(0, 200),
    };
    sheet.validations = sheet.validations.filter((r) => {
      const rr = parseSheetRange(sheet, r.range);
      return !rr || !(rr.r1 === range.r1 && rr.r2 === range.r2 && rr.c1 === range.c1 && rr.c2 === range.c2);
    });
    sheet.validations.push(rule);
    let invalid = 0;
    for (let row = range.r1; row <= range.r2; row++) {
      for (let col = range.c1; col <= range.c2; col++) {
        const v = getCell(sheet, row, col)?.v;
        if (!isBlank(v) && validateValue(rule, v ?? null) !== null) invalid++;
      }
    }
    const desc = type === "list" ? `a dropdown (${values.slice(0, 6).join(", ")}${values.length > 6 ? ", …" : ""})` : `${type} rule${rule.min !== undefined ? ` min ${rule.min}` : ""}${rule.max !== undefined ? ` max ${rule.max}` : ""}`;
    return done(replaceSheet(workbook, sheet), `Added ${desc} to ${rule.range} on "${sheet.name}"${invalid ? `; ${plural(invalid, "existing value")} do not meet the rule (left unchanged)` : ""}.`, { focusSheetId: sheet.id });
  },

  remove_data_validation(workbook, input) {
    const { sheet } = sheetEdit(workbook, input);
    const rangeText = str(input, "range");
    const before = sheet.validations.length;
    if (rangeText && rangeText !== "all") {
      const range = requireRange(sheet, rangeText);
      sheet.validations = sheet.validations.filter((r) => {
        const rr = parseSheetRange(sheet, r.range);
        return !rr || !rangesOverlap(rr, range);
      });
    } else {
      sheet.validations = [];
    }
    return done(replaceSheet(workbook, sheet), `Removed ${plural(before - sheet.validations.length, "validation rule")} from "${sheet.name}".`, { focusSheetId: sheet.id });
  },

  analyze_reference_format(workbook, input, ctx) {
    const { template } = resolveTemplate(workbook, { source: str(input, "source") ?? "reference" }, "source", ctx);
    return readOnly(workbook, `Analyzed the format of "${template.name}"`, describeTemplate(template));
  },

  save_template(workbook, input, ctx) {
    const name = str(input, "name", true)!.slice(0, 80);
    let template: Template;
    const embedded = obj(input, "_template");
    if (embedded) {
      template = embedded as unknown as Template;
    } else {
      const source = str(input, "source", true)!;
      if (source.toLowerCase() === "reference") {
        if (!ctx.reference) throw new OperationError("No reference file is attached to this request.");
        template = buildTemplate(ctx.reference, num(input, "header_row") ?? detectHeaderRow(ctx.reference), name, ctx.newId(), ctx.now, str(input, "description"));
      } else {
        const sheet = requireSheet(workbook, source);
        template = buildTemplate(sheet, num(input, "header_row") ?? detectHeaderRow(sheet), name, ctx.newId(), ctx.now, str(input, "description"));
      }
    }
    const templates = workbook.templates.filter((t) => t.name.toLowerCase() !== name.toLowerCase());
    templates.push(template);
    const setDefault = bool(input, "set_as_default");
    return done(
      { ...workbook, templates, defaultTemplateId: setDefault ? template.id : workbook.defaultTemplateId },
      `Saved template "${name}" (${plural(template.columns.length, "column")})${setDefault ? " and set it as the default for new imported sheets" : ""}.`,
      { recordedInput: { ...input, _template: template } },
    );
  },

  apply_template(workbook, input, ctx) {
    const target = requireSheet(workbook, str(input, "target_sheet") ?? str(input, "sheet"));
    const { template } = resolveTemplate(workbook, input, "template", ctx);
    const headerRow = num(input, "header_row") ?? detectHeaderRow(target);
    const { workbook: next, notes } = applyTemplateToSheet(workbook, target, template, {
      rearrange: bool(input, "rearrange_columns"),
      headerRow,
      ctx,
    });
    return done(next, `Applied the format of "${template.name}" to "${target.name}"${notes.length ? `; ${notes.join("; ")}` : ""}. Existing values were kept.`, {
      structural: true,
      focusSheetId: target.id,
      recordedInput: { ...input, _template: template },
    });
  },

  set_default_template(workbook, input) {
    const name = str(input, "template");
    if (!name || name === "none") {
      return done({ ...workbook, defaultTemplateId: null }, "Cleared the default template.");
    }
    const template = workbook.templates.find((t) => t.id === name || t.name.toLowerCase() === name.toLowerCase());
    if (!template) throw new OperationError(`Template "${name}" was not found.`);
    return done({ ...workbook, defaultTemplateId: template.id }, `New imported sheets will use the "${template.name}" template.`);
  },

  export_formatted_excel(workbook, input) {
    const format = str(input, "format") === "csv" ? "csv" : "xlsx";
    const sheet = format === "csv" ? requireSheet(workbook, str(input, "sheet")) : undefined;
    return {
      workbook,
      mutated: false,
      structural: false,
      summary: format === "xlsx"
        ? "The Excel download will start when the user confirms. It keeps formatting, formulas, merges, frozen panes, conditional formatting and dropdowns."
        : `The CSV download of "${sheet!.name}" will start when the user confirms. CSV keeps raw values only, not formatting or formulas.`,
      clientAction: { type: "export", format, sheetId: sheet?.id },
    };
  },

  undo_formatting(workbook, input) {
    const steps = Math.max(1, Math.min(20, Math.floor(num(input, "steps", 1)!)));
    return {
      workbook,
      mutated: false,
      structural: false,
      summary: `Undo of the last ${plural(steps, "change")} is queued; the app applies it from its change history. Make no further changes in this turn.`,
      clientAction: { type: "undo", steps },
    };
  },
};

function parseIndexBlocks(text: string, axis: "row" | "col"): Array<{ start: number; count: number }> {
  const indices: number[] = [];
  for (const part of text.split(",").map((p) => p.trim()).filter(Boolean)) {
    const [a, b] = part.split(":").map((x) => x.trim());
    const toIndex = (x: string) => (axis === "row" ? Number(x) - 1 : lettersToCol(x));
    const start = toIndex(a);
    const end = b === undefined ? start : toIndex(b);
    if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end < 0) {
      throw new OperationError(`"${part}" is not a valid ${axis === "row" ? "row range like 5:7" : "column range like C:D"}.`);
    }
    for (let i = Math.min(start, end); i <= Math.max(start, end); i++) indices.push(i);
  }
  if (!indices.length) throw new OperationError("Nothing to delete.");
  if (indices.length > 50_000) throw new OperationError("Too many rows in one step.");
  return toBlocks([...new Set(indices)].sort((x, y) => x - y));
}

function toBlocks(sorted: number[]): Array<{ start: number; count: number }> {
  const blocks: Array<{ start: number; count: number }> = [];
  for (const index of sorted) {
    const last = blocks.at(-1);
    if (last && last.start + last.count === index) last.count++;
    else blocks.push({ start: index, count: 1 });
  }
  return blocks;
}

/** Returns an error message when a value breaks a validation rule, else null. */
export function validateValue(rule: ValidationRule, value: CellValue): string | null {
  if (isBlank(value)) return null;
  const message = rule.message;
  switch (rule.type) {
    case "list": {
      const ok = (rule.values ?? []).some((v) => v.toLowerCase() === cellText(value).toLowerCase());
      return ok ? null : message ?? `Choose one of: ${(rule.values ?? []).join(", ")}.`;
    }
    case "wholeNumber":
    case "decimal": {
      const n = typeof value === "number" ? value : parseNumberString(cellText(value));
      if (n === null || (rule.type === "wholeNumber" && !Number.isInteger(n))) return message ?? `Enter a ${rule.type === "wholeNumber" ? "whole number" : "number"}.`;
      if (rule.min !== undefined && n < rule.min) return message ?? `Enter a value of at least ${rule.min}.`;
      if (rule.max !== undefined && n > rule.max) return message ?? `Enter a value of at most ${rule.max}.`;
      return null;
    }
    case "date": {
      const n = typeof value === "number" ? value : parseDateString(cellText(value));
      if (n === null) return message ?? "Enter a valid date.";
      if (rule.min !== undefined && n < rule.min) return message ?? "That date is too early.";
      if (rule.max !== undefined && n > rule.max) return message ?? "That date is too late.";
      return null;
    }
    case "textLength": {
      const len = cellText(value).length;
      if (rule.min !== undefined && len < rule.min) return message ?? `Enter at least ${rule.min} characters.`;
      if (rule.max !== undefined && len > rule.max) return message ?? `Enter at most ${rule.max} characters.`;
      return null;
    }
  }
  return null;
}

export function workbookOverview(workbook: Workbook) {
  return {
    activeSheet: findSheet(workbook, null)?.name,
    sheets: workbook.sheets.map((sheet) => {
      const used = usedRange(sheet);
      const headerRow = used ? detectHeaderRow(sheet) : 1;
      return {
        name: sheet.name,
        usedRange: used ? rangeToA1(normalizeRange({ r1: 0, c1: 0, r2: used.r2, c2: used.c2 })) : "empty",
        headerRow,
        dataRows: used ? Math.max(0, used.r2 + 1 - headerRow) : 0,
        columns: used ? headerMap(sheet, headerRow).map((h) => `${h.letter}: ${h.name || "(blank)"}`) : [],
        frozen: sheet.freeze,
        merges: sheet.merges.length,
        conditionalRules: sheet.conditionalFormats.map((r) => ({ id: r.id, range: r.range, testColumn: r.testColumn, condition: r.condition, style: r.style })),
        validations: sheet.validations.map((r) => ({ range: r.range, type: r.type, values: r.values?.slice(0, 10) })),
        filter: sheet.filter,
        alternatingRows: !!sheet.banding,
      };
    }),
    templates: workbook.templates.map((t) => ({ id: t.id, name: t.name, columns: t.columns.map((c) => c.name) })),
    defaultTemplate: workbook.templates.find((t) => t.id === workbook.defaultTemplateId)?.name ?? null,
  };
}

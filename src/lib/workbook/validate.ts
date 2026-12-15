// Shape checks for workbooks and reference sheets arriving from the browser.
// Drops anything malformed instead of trusting it.

import { parseA1, parseRange } from "./address.ts";
import { createSheet } from "./model.ts";
import { MAX_COLS, MAX_ROWS, type Cell, type CellStyle, type FilterCondition, type Sheet, type Template, type Workbook } from "./types.ts";

const MAX_SHEETS = 50;
const MAX_CELLS = 1_500_000;
const MAX_TEXT = 32_767;

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function cleanStyle(value: unknown): CellStyle | undefined {
  if (!isRecord(value)) return undefined;
  const style: Record<string, unknown> = {};
  for (const key of ["bold", "italic", "underline", "strike", "wrap"]) if (typeof value[key] === "boolean") style[key] = value[key];
  for (const key of ["fontFamily", "color", "fill", "numFmt"]) if (typeof value[key] === "string" && (value[key] as string).length <= 200) style[key] = value[key];
  if (typeof value.fontSize === "number" && value.fontSize > 0 && value.fontSize <= 409) style.fontSize = value.fontSize;
  if (["left", "center", "right"].includes(value.hAlign as string)) style.hAlign = value.hAlign;
  if (["top", "middle", "bottom"].includes(value.vAlign as string)) style.vAlign = value.vAlign;
  for (const key of ["borderTop", "borderRight", "borderBottom", "borderLeft"]) {
    const b = value[key];
    if (isRecord(b) && typeof b.style === "string" && typeof b.color === "string") style[key] = { style: b.style, color: b.color };
  }
  return Object.keys(style).length ? (style as CellStyle) : undefined;
}

function cleanCell(value: unknown): Cell | null {
  if (!isRecord(value)) return null;
  const cell: Cell = {};
  const v = value.v;
  if (typeof v === "string") cell.v = v.slice(0, MAX_TEXT);
  else if (typeof v === "number" && Number.isFinite(v)) cell.v = v;
  else if (typeof v === "boolean") cell.v = v;
  if (typeof value.f === "string" && value.f.startsWith("=") && value.f.length <= 8192) cell.f = value.f;
  const s = cleanStyle(value.s);
  if (s) cell.s = s;
  return cell.v !== undefined || cell.f || cell.s ? cell : null;
}

function cleanSizes(value: unknown, max: number): Record<string, number> {
  const out: Record<string, number> = {};
  if (!isRecord(value)) return out;
  for (const [key, size] of Object.entries(value)) {
    const index = Number(key);
    if (Number.isInteger(index) && index >= 0 && index < max && typeof size === "number" && size > 0 && size <= 2000) out[key] = size;
  }
  return out;
}

function validRange(text: unknown): text is string {
  return typeof text === "string" && text.length <= 40 && parseRange(text, { rowCount: MAX_ROWS, colCount: MAX_COLS }) !== null;
}

export function parseSheet(value: unknown, budget: { cells: number }): Sheet | null {
  if (!isRecord(value) || typeof value.id !== "string" || typeof value.name !== "string" || !isRecord(value.cells)) return null;
  const sheet = createSheet(value.id.slice(0, 80), value.name.slice(0, 100));
  for (const [key, raw] of Object.entries(value.cells)) {
    if (budget.cells-- <= 0) return null;
    const ref = parseA1(key);
    if (!ref || ref.row >= MAX_ROWS || ref.col >= MAX_COLS || key !== key.toUpperCase()) continue;
    const cell = cleanCell(raw);
    if (cell) sheet.cells[key] = cell;
  }
  if (typeof value.rowCount === "number") sheet.rowCount = Math.min(MAX_ROWS, Math.max(sheet.rowCount, Math.floor(value.rowCount)));
  if (typeof value.colCount === "number") sheet.colCount = Math.min(MAX_COLS, Math.max(sheet.colCount, Math.floor(value.colCount)));
  sheet.colWidths = cleanSizes(value.colWidths, MAX_COLS);
  sheet.rowHeights = cleanSizes(value.rowHeights, MAX_ROWS);
  if (isRecord(value.columnStyles)) {
    for (const [letter, style] of Object.entries(value.columnStyles)) {
      const s = cleanStyle(style);
      if (/^[A-Z]{1,3}$/.test(letter) && s) sheet.columnStyles[letter] = s;
    }
  }
  if (Array.isArray(value.merges)) sheet.merges = value.merges.filter(validRange).slice(0, 5000);
  if (isRecord(value.freeze)) {
    sheet.freeze = {
      rows: Math.max(0, Math.min(50, Math.floor(Number(value.freeze.rows) || 0))),
      cols: Math.max(0, Math.min(20, Math.floor(Number(value.freeze.cols) || 0))),
    };
  }
  if (Array.isArray(value.conditionalFormats)) {
    sheet.conditionalFormats = value.conditionalFormats
      .filter((r): r is Record<string, unknown> => isRecord(r) && typeof r.id === "string" && validRange(r.range) && isRecord(r.condition) && typeof r.condition.kind === "string")
      .slice(0, 200)
      .map((r) => ({
        id: r.id as string,
        range: r.range as string,
        condition: r.condition as unknown as Sheet["conditionalFormats"][number]["condition"],
        testColumn: typeof r.testColumn === "string" && /^[A-Z]{1,3}$/.test(r.testColumn) ? r.testColumn : undefined,
        style: (cleanStyle(r.style) ?? {}) as Sheet["conditionalFormats"][number]["style"],
      }));
  }
  if (Array.isArray(value.validations)) {
    sheet.validations = value.validations
      .filter((r): r is Record<string, unknown> => isRecord(r) && typeof r.id === "string" && validRange(r.range) && typeof r.type === "string")
      .slice(0, 200)
      .map((r) => ({
        id: r.id as string,
        range: r.range as string,
        type: r.type as Sheet["validations"][number]["type"],
        values: Array.isArray(r.values) ? r.values.map(String).slice(0, 500) : undefined,
        min: typeof r.min === "number" ? r.min : undefined,
        max: typeof r.max === "number" ? r.max : undefined,
        strict: r.strict !== false,
        message: typeof r.message === "string" ? r.message.slice(0, 200) : undefined,
      }));
  }
  if (isRecord(value.filter) && typeof value.filter.headerRow === "number" && Array.isArray(value.filter.conditions)) {
    sheet.filter = {
      headerRow: Math.max(1, Math.floor(value.filter.headerRow)),
      conditions: value.filter.conditions.filter((c) => isRecord(c) && typeof c.column === "string" && typeof c.kind === "string") as unknown as FilterCondition[],
    };
  }
  if (isRecord(value.banding) && typeof value.banding.headerRow === "number" && typeof value.banding.firstColumn === "string" && typeof value.banding.lastColumn === "string") {
    sheet.banding = {
      headerRow: Math.max(1, Math.floor(value.banding.headerRow)),
      firstColumn: value.banding.firstColumn,
      lastColumn: value.banding.lastColumn,
      evenFill: String(value.banding.evenFill ?? "#F2F6FC"),
      oddFill: String(value.banding.oddFill ?? "#FFFFFF"),
    };
  }
  return sheet;
}

export function parseWorkbook(value: unknown): Workbook | null {
  if (!isRecord(value) || value.version !== 1 || typeof value.id !== "string" || !Array.isArray(value.sheets)) return null;
  if (!value.sheets.length || value.sheets.length > MAX_SHEETS) return null;
  const budget = { cells: MAX_CELLS };
  const sheets: Sheet[] = [];
  for (const raw of value.sheets) {
    const sheet = parseSheet(raw, budget);
    if (!sheet) return null;
    sheets.push(sheet);
  }
  const ids = new Set(sheets.map((s) => s.id));
  if (ids.size !== sheets.length) return null;
  const templates: Template[] = Array.isArray(value.templates)
    ? value.templates
        .filter((t): t is Record<string, unknown> => isRecord(t) && typeof t.id === "string" && typeof t.name === "string" && Array.isArray(t.columns))
        .slice(0, 100)
        .map((t) => ({
          ...(t as unknown as Template),
          headerRow: typeof t.headerRow === "number" && t.headerRow >= 1 ? Math.floor(t.headerRow) : 1,
          columns: (t.columns as unknown[]).filter(isRecord).map((c) => ({ ...(c as unknown as Template["columns"][number]), name: String(c.name ?? "") })),
          freeze: isRecord(t.freeze) ? { rows: Number(t.freeze.rows) || 0, cols: Number(t.freeze.cols) || 0 } : { rows: 0, cols: 0 },
          banding: isRecord(t.banding) ? { evenFill: String(t.banding.evenFill), oddFill: String(t.banding.oddFill) } : null,
          conditionalFormats: Array.isArray(t.conditionalFormats) ? (t.conditionalFormats.filter(isRecord) as unknown as Template["conditionalFormats"]) : [],
          validations: Array.isArray(t.validations) ? (t.validations.filter(isRecord) as unknown as Template["validations"]) : [],
          titleCells: isRecord(t.titleCells) ? (t.titleCells as Template["titleCells"]) : {},
          titleMerges: Array.isArray(t.titleMerges) ? t.titleMerges.filter(validRange) : [],
        }))
    : [];
  return {
    version: 1,
    id: value.id,
    name: typeof value.name === "string" ? value.name.slice(0, 100) : "Workbook",
    sheets,
    activeSheetId: typeof value.activeSheetId === "string" && ids.has(value.activeSheetId) ? value.activeSheetId : sheets[0].id,
    templates,
    defaultTemplateId: typeof value.defaultTemplateId === "string" ? value.defaultTemplateId : null,
    updatedAt: typeof value.updatedAt === "string" ? value.updatedAt : new Date(0).toISOString(),
  };
}

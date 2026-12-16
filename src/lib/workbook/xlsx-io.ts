// Excel (.xlsx) and CSV import/export for the workbook model.
// Works in the browser (dynamic import from a client component) and in Node.

import ExcelJS from "exceljs";
import Papa from "papaparse";
import {
  colToLetters,
  lettersToCol,
  parseRange,
  rangeToA1,
  toA1,
  type RangeRef,
} from "./address.ts";
import { formatCellValue, isDateFormat, parseDateString } from "./numfmt.ts";
import {
  MAX_COLS,
  MAX_ROWS,
  MIN_COLS,
  MIN_ROWS,
  type Border,
  type BorderStyle,
  type Cell,
  type CellStyle,
  type CellValue,
  type Condition,
  type ConditionalRule,
  type Sheet,
  type ValidationRule,
  type Workbook,
} from "./types.ts";

// exceljs supports worksheet.dataValidations at runtime but omits it from its types.
type WorksheetWithValidations = {
  dataValidations: {
    model: Record<string, ExcelJS.DataValidation | undefined>;
    add(address: string, validation: ExcelJS.DataValidation): void;
  };
};

export type GetValue = (sheetId: string, row: number, col: number) => unknown;

const PX_PER_CHAR = 7;
const PT_PER_PX = 0.75;
const EXCEL_EPOCH_OFFSET_DAYS = 25569; // 1970-01-01 as an Excel serial number
const MS_PER_DAY = 86_400_000;
const ROW_HEADROOM = 20;
const COL_HEADROOM = 2;

// ---------------------------------------------------------------------------
// Shared helpers

function newId(): string {
  return globalThis.crypto.randomUUID();
}

export function emptySheet(name: string, id?: string): Sheet {
  return {
    id: id ?? newId(),
    name,
    cells: {},
    rowCount: MIN_ROWS,
    colCount: MIN_COLS,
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

function toArgb(hex: string | undefined): string | undefined {
  if (!hex) return undefined;
  const clean = hex.replace(/^#/, "");
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return undefined;
  return `FF${clean.toUpperCase()}`;
}

function fromArgb(color: Partial<ExcelJS.Color> | undefined): string | undefined {
  const argb = color?.argb;
  if (typeof argb !== "string") return undefined;
  const hex = argb.length === 8 ? argb.slice(2) : argb;
  if (!/^[0-9a-fA-F]{6}$/.test(hex)) return undefined;
  return `#${hex.toUpperCase()}`;
}

function cellKey(row: number, col: number): string {
  return toA1(row, col);
}

function parseKey(key: string): { row: number; col: number } | null {
  const range = parseRange(key);
  return range ? { row: range.r1, col: range.c1 } : null;
}

function usedBounds(sheet: Sheet, includeEmptyStyled = true) {
  let lastRow = -1;
  let lastCol = -1;
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const hasContent =
      cell.f !== undefined ||
      (cell.v !== undefined && cell.v !== null && cell.v !== "");
    if (!hasContent && !(includeEmptyStyled && cell.s)) continue;
    const ref = parseKey(key);
    if (!ref) continue;
    if (ref.row > lastRow) lastRow = ref.row;
    if (ref.col > lastCol) lastCol = ref.col;
  }
  return { lastRow, lastCol };
}

function dateToSerial(date: Date): number {
  return date.getTime() / MS_PER_DAY + EXCEL_EPOCH_OFFSET_DAYS;
}

function isErrorValue(value: unknown): value is { error: string } {
  return (
    typeof value === "object" &&
    value !== null &&
    typeof (value as { error?: unknown }).error === "string"
  );
}

function resolvedValue(
  sheet: Sheet,
  row: number,
  col: number,
  cell: Cell,
  getValue?: GetValue,
): CellValue | { error: string } {
  if (cell.f !== undefined && getValue) {
    const computed = getValue(sheet.id, row, col);
    if (isErrorValue(computed)) return { error: computed.error };
    if (
      computed === null ||
      typeof computed === "string" ||
      typeof computed === "number" ||
      typeof computed === "boolean"
    ) {
      return computed;
    }
  }
  return cell.v ?? null;
}

// ---------------------------------------------------------------------------
// Style conversion

const BORDER_TO_EXCEL: Record<BorderStyle, ExcelJS.BorderStyle> = {
  thin: "thin",
  medium: "medium",
  thick: "thick",
  dashed: "dashed",
  dotted: "dotted",
  double: "double",
};

function borderFromExcel(border: Partial<ExcelJS.Border> | undefined): Border | undefined {
  if (!border?.style) return undefined;
  const map: Partial<Record<ExcelJS.BorderStyle, BorderStyle>> = {
    thin: "thin",
    hair: "thin",
    medium: "medium",
    thick: "thick",
    dashed: "dashed",
    mediumDashed: "dashed",
    dashDot: "dashed",
    dashDotDot: "dashed",
    mediumDashDot: "dashed",
    mediumDashDotDot: "dashed",
    slantDashDot: "dashed",
    dotted: "dotted",
    double: "double",
  };
  const style = map[border.style];
  if (!style) return undefined;
  return { style, color: fromArgb(border.color) ?? "#000000" };
}

function styleToExcel(style: CellStyle): Partial<ExcelJS.Style> {
  const result: Partial<ExcelJS.Style> = {};
  const font: Partial<ExcelJS.Font> = {};
  if (style.bold) font.bold = true;
  if (style.italic) font.italic = true;
  if (style.underline) font.underline = true;
  if (style.strike) font.strike = true;
  if (style.fontFamily) font.name = style.fontFamily;
  if (style.fontSize) font.size = style.fontSize;
  const color = toArgb(style.color);
  if (color) font.color = { argb: color };
  if (Object.keys(font).length) result.font = font;

  const fill = toArgb(style.fill);
  if (fill) {
    result.fill = { type: "pattern", pattern: "solid", fgColor: { argb: fill } };
  }

  const alignment: Partial<ExcelJS.Alignment> = {};
  if (style.hAlign) alignment.horizontal = style.hAlign;
  if (style.vAlign) alignment.vertical = style.vAlign;
  if (style.wrap) alignment.wrapText = true;
  if (Object.keys(alignment).length) result.alignment = alignment;

  if (style.numFmt) result.numFmt = style.numFmt;

  const border: Partial<ExcelJS.Borders> = {};
  const sides = [
    ["top", style.borderTop],
    ["right", style.borderRight],
    ["bottom", style.borderBottom],
    ["left", style.borderLeft],
  ] as const;
  for (const [side, value] of sides) {
    if (value) {
      border[side] = {
        style: BORDER_TO_EXCEL[value.style] ?? "thin",
        color: { argb: toArgb(value.color) ?? "FF000000" },
      };
    }
  }
  if (Object.keys(border).length) result.border = border;
  return result;
}

function styleFromExcel(style: Partial<ExcelJS.Style> | undefined): CellStyle | undefined {
  if (!style) return undefined;
  const result: CellStyle = {};
  const font = style.font;
  if (font) {
    if (font.bold) result.bold = true;
    if (font.italic) result.italic = true;
    if (font.underline && font.underline !== "none") result.underline = true;
    if (font.strike) result.strike = true;
    if (font.name && font.name !== "Calibri") result.fontFamily = font.name;
    if (font.size && font.size !== 11) result.fontSize = font.size;
    const color = fromArgb(font.color);
    if (color && color !== "#000000") result.color = color;
  }
  const fill = style.fill;
  if (fill && fill.type === "pattern" && fill.pattern === "solid") {
    const color = fromArgb(fill.fgColor) ?? fromArgb(fill.bgColor);
    if (color) result.fill = color;
  }
  const alignment = style.alignment;
  if (alignment) {
    if (
      alignment.horizontal === "left" ||
      alignment.horizontal === "center" ||
      alignment.horizontal === "right"
    ) {
      result.hAlign = alignment.horizontal;
    } else if (alignment.horizontal === "centerContinuous") {
      result.hAlign = "center";
    }
    if (
      alignment.vertical === "top" ||
      alignment.vertical === "middle" ||
      alignment.vertical === "bottom"
    ) {
      result.vAlign = alignment.vertical;
    }
    if (alignment.wrapText) result.wrap = true;
  }
  if (style.numFmt && style.numFmt !== "General") result.numFmt = style.numFmt;
  const border = style.border;
  if (border) {
    const top = borderFromExcel(border.top);
    const right = borderFromExcel(border.right);
    const bottom = borderFromExcel(border.bottom);
    const left = borderFromExcel(border.left);
    if (top) result.borderTop = top;
    if (right) result.borderRight = right;
    if (bottom) result.borderBottom = bottom;
    if (left) result.borderLeft = left;
  }
  return Object.keys(result).length ? result : undefined;
}

// ---------------------------------------------------------------------------
// Conditional formats

function formulaLiteral(value: string | number | undefined): string {
  if (typeof value === "number" && Number.isFinite(value)) return String(value);
  const text = String(value ?? "");
  if (/^-?\d+(\.\d+)?$/.test(text.trim())) return text.trim();
  return `"${text.replace(/"/g, '""')}"`;
}

function textLiteral(value: string | number | undefined): string {
  return `"${String(value ?? "").replace(/"/g, '""')}"`;
}

/** Builds an Excel expression formula (without "=") for a rule anchored at its range top-left. */
export function conditionToExpression(rule: ConditionalRule, range: RangeRef): string | null {
  const testCol = rule.testColumn ? lettersToCol(rule.testColumn) : -1;
  const anchorRow = range.r1 + 1;
  const ref =
    testCol >= 0
      ? `$${colToLetters(testCol)}${anchorRow}`
      : `${colToLetters(range.c1)}${anchorRow}`;
  const colRange =
    testCol >= 0
      ? `$${colToLetters(testCol)}$${range.r1 + 1}:$${colToLetters(testCol)}$${range.r2 + 1}`
      : `$${colToLetters(range.c1)}$${range.r1 + 1}:$${colToLetters(range.c2)}$${range.r2 + 1}`;
  const c: Condition = rule.condition;
  switch (c.kind) {
    case "equals":
      return `${ref}=${formulaLiteral(c.value)}`;
    case "notEquals":
      return `${ref}<>${formulaLiteral(c.value)}`;
    case "contains":
      return `ISNUMBER(SEARCH(${textLiteral(c.value)},${ref}))`;
    case "notContains":
      return `ISERROR(SEARCH(${textLiteral(c.value)},${ref}))`;
    case "startsWith": {
      const text = String(c.value ?? "");
      return `LEFT(${ref},${text.length})=${textLiteral(text)}`;
    }
    case "greaterThan":
      return `${ref}>${formulaLiteral(c.value)}`;
    case "greaterThanOrEqual":
      return `${ref}>=${formulaLiteral(c.value)}`;
    case "lessThan":
      return `${ref}<${formulaLiteral(c.value)}`;
    case "lessThanOrEqual":
      return `${ref}<=${formulaLiteral(c.value)}`;
    case "between":
      return `AND(${ref}>=${formulaLiteral(c.value)},${ref}<=${formulaLiteral(c.value2)})`;
    case "blank":
      return `LEN(TRIM(${ref}))=0`;
    case "notBlank":
      return `LEN(TRIM(${ref}))>0`;
    case "duplicate":
      return `COUNTIF(${colRange},${ref})>1`;
    case "unique":
      return `COUNTIF(${colRange},${ref})=1`;
    case "top":
      return `${ref}>=LARGE(${colRange},${Math.max(1, Math.floor(c.count ?? 10))})`;
    case "bottom":
      return `${ref}<=SMALL(${colRange},${Math.max(1, Math.floor(c.count ?? 10))})`;
    case "aboveAverage":
      return `${ref}>AVERAGE(${colRange})`;
    case "belowAverage":
      return `${ref}<AVERAGE(${colRange})`;
    case "formula": {
      const formula = (c.formula ?? "").trim().replace(/^=/, "");
      return formula || null;
    }
    default:
      return null;
  }
}

const REF = String.raw`(\$?)([A-Z]{1,3})(\$?)(\d+)`;
const RANGE = String.raw`\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+`;
const VAL = String.raw`("(?:[^"]|"")*"|-?\d+(?:\.\d+)?)`;
const STR = String.raw`("(?:[^"]|"")*")`;

function parseLiteral(text: string): string | number {
  if (text.startsWith('"')) return text.slice(1, -1).replace(/""/g, '"');
  return Number(text);
}

function refTestColumn(colAbs: string, rowAbs: string, letters: string): string | undefined {
  return colAbs === "$" && rowAbs !== "$" ? letters : undefined;
}

/** Parses expressions produced by conditionToExpression back into a Condition. */
export function expressionToCondition(
  expression: string,
): { condition: Condition; testColumn?: string } {
  const f = expression.trim().replace(/^=/, "");
  const tries: Array<[RegExp, (m: RegExpExecArray) => { condition: Condition; testColumn?: string }]> = [
    [
      new RegExp(`^${REF}(>=|<=|<>|=|>|<)${VAL}$`),
      (m) => {
        const op = m[5];
        const kind =
          op === "=" ? "equals"
          : op === "<>" ? "notEquals"
          : op === ">=" ? "greaterThanOrEqual"
          : op === "<=" ? "lessThanOrEqual"
          : op === ">" ? "greaterThan"
          : "lessThan";
        return {
          condition: { kind, value: parseLiteral(m[6]) },
          testColumn: refTestColumn(m[1], m[3], m[2]),
        };
      },
    ],
    [
      new RegExp(`^ISNUMBER\\(SEARCH\\(${STR},${REF}\\)\\)$`),
      (m) => ({
        condition: { kind: "contains", value: parseLiteral(m[1]) },
        testColumn: refTestColumn(m[2], m[4], m[3]),
      }),
    ],
    [
      new RegExp(`^ISERROR\\(SEARCH\\(${STR},${REF}\\)\\)$`),
      (m) => ({
        condition: { kind: "notContains", value: parseLiteral(m[1]) },
        testColumn: refTestColumn(m[2], m[4], m[3]),
      }),
    ],
    [
      new RegExp(`^LEFT\\(${REF},\\d+\\)=${STR}$`),
      (m) => ({
        condition: { kind: "startsWith", value: parseLiteral(m[5]) },
        testColumn: refTestColumn(m[1], m[3], m[2]),
      }),
    ],
    [
      new RegExp(`^AND\\(${REF}>=${VAL},\\$?[A-Z]{1,3}\\$?\\d+<=${VAL}\\)$`),
      (m) => ({
        condition: { kind: "between", value: parseLiteral(m[5]), value2: parseLiteral(m[6]) },
        testColumn: refTestColumn(m[1], m[3], m[2]),
      }),
    ],
    [
      new RegExp(`^LEN\\(TRIM\\(${REF}\\)\\)(=0|>0)$`),
      (m) => ({
        condition: { kind: m[5] === "=0" ? "blank" : "notBlank" },
        testColumn: refTestColumn(m[1], m[3], m[2]),
      }),
    ],
    [
      new RegExp(`^COUNTIF\\(${RANGE},${REF}\\)(>1|=1)$`),
      (m) => ({
        condition: { kind: m[5] === ">1" ? "duplicate" : "unique" },
        testColumn: refTestColumn(m[1], m[3], m[2]),
      }),
    ],
    [
      new RegExp(`^${REF}(>=LARGE|<=SMALL)\\(${RANGE},(\\d+)\\)$`),
      (m) => ({
        condition: { kind: m[5] === ">=LARGE" ? "top" : "bottom", count: Number(m[6]) },
        testColumn: refTestColumn(m[1], m[3], m[2]),
      }),
    ],
    [
      new RegExp(`^${REF}(>|<)AVERAGE\\(${RANGE}\\)$`),
      (m) => ({
        condition: { kind: m[5] === ">" ? "aboveAverage" : "belowAverage" },
        testColumn: refTestColumn(m[1], m[3], m[2]),
      }),
    ],
  ];
  for (const [regex, build] of tries) {
    const match = regex.exec(f);
    if (match) return build(match);
  }
  return { condition: { kind: "formula", formula: `=${f}` } };
}

function cfStyleToExcel(style: ConditionalRule["style"]): Partial<ExcelJS.Style> {
  const result: Partial<ExcelJS.Style> = {};
  const font: Partial<ExcelJS.Font> = {};
  if (style.bold) font.bold = true;
  if (style.italic) font.italic = true;
  if (style.underline) font.underline = true;
  if (style.strike) font.strike = true;
  const color = toArgb(style.color);
  if (color) font.color = { argb: color };
  if (Object.keys(font).length) result.font = font;
  const fill = toArgb(style.fill);
  if (fill) {
    result.fill = { type: "pattern", pattern: "solid", bgColor: { argb: fill }, fgColor: { argb: fill } };
  }
  return result;
}

function cfStyleFromExcel(style: Partial<ExcelJS.Style> | undefined): ConditionalRule["style"] {
  const result: ConditionalRule["style"] = {};
  if (!style) return result;
  if (style.font?.bold) result.bold = true;
  if (style.font?.italic) result.italic = true;
  if (style.font?.underline && style.font.underline !== "none") result.underline = true;
  if (style.font?.strike) result.strike = true;
  const color = fromArgb(style.font?.color);
  if (color) result.color = color;
  const fill = style.fill;
  if (fill && fill.type === "pattern") {
    const fillColor = fromArgb(fill.bgColor) ?? fromArgb(fill.fgColor);
    if (fillColor) result.fill = fillColor;
  }
  return result;
}

function cfRuleFromExcel(
  rule: ExcelJS.ConditionalFormattingRule,
): { condition: Condition; testColumn?: string } | null {
  switch (rule.type) {
    case "expression": {
      const formula = rule.formulae?.[0];
      return typeof formula === "string" ? expressionToCondition(formula) : null;
    }
    case "cellIs": {
      const values = (rule.formulae ?? []).map((v) => String(v));
      const literal = (text: string | undefined) => {
        if (text === undefined) return undefined;
        if (/^"(?:[^"]|"")*"$/.test(text)) return text.slice(1, -1).replace(/""/g, '"');
        if (/^-?\d+(\.\d+)?$/.test(text)) return Number(text);
        return undefined;
      };
      const v1 = literal(values[0]);
      if (v1 === undefined) return null;
      const operator = rule.operator as string | undefined;
      const kindMap: Record<string, Condition["kind"]> = {
        equal: "equals",
        notEqual: "notEquals",
        greaterThan: "greaterThan",
        greaterThanOrEqual: "greaterThanOrEqual",
        lessThan: "lessThan",
        lessThanOrEqual: "lessThanOrEqual",
        between: "between",
      };
      const kind = operator ? kindMap[operator] : undefined;
      if (!kind) return null;
      if (kind === "between") {
        const v2 = literal(values[1]);
        if (v2 === undefined) return null;
        return { condition: { kind, value: v1, value2: v2 } };
      }
      return { condition: { kind, value: v1 } };
    }
    case "containsText": {
      if (rule.operator === "containsText" && rule.text) {
        return { condition: { kind: "contains", value: rule.text } };
      }
      if (rule.operator === "containsBlanks") return { condition: { kind: "blank" } };
      if (rule.operator === "notContainsBlanks") return { condition: { kind: "notBlank" } };
      return null;
    }
    case "top10": {
      if (rule.percent) return null;
      return { condition: { kind: rule.bottom ? "bottom" : "top", count: rule.rank } };
    }
    case "aboveAverage":
      return { condition: { kind: rule.aboveAverage === false ? "belowAverage" : "aboveAverage" } };
    default:
      return null;
  }
}

// ---------------------------------------------------------------------------
// Export

function sanitizeSheetName(name: string, used: Set<string>): string {
  let base = name.replace(/[\[\]:*?/\\]/g, " ").trim().slice(0, 31) || "Sheet";
  base = base.replace(/^'+|'+$/g, "") || "Sheet";
  let candidate = base;
  let n = 2;
  while (used.has(candidate.toLowerCase())) {
    const suffix = ` (${n++})`;
    candidate = base.slice(0, 31 - suffix.length) + suffix;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

function mergeStyles(...styles: Array<CellStyle | undefined>): CellStyle | undefined {
  let result: CellStyle | undefined;
  for (const style of styles) {
    if (!style) continue;
    result = { ...(result ?? {}), ...style };
  }
  return result;
}

/**
 * Banding fill for a 0-based row: data rows are numbered from 1 starting just
 * below the header row; odd-numbered rows use oddFill, even-numbered evenFill.
 */
export function bandingFillFor(sheet: Sheet, row: number, col: number): string | undefined {
  const banding = sheet.banding;
  if (!banding) return undefined;
  const first = lettersToCol(banding.firstColumn);
  const last = lettersToCol(banding.lastColumn);
  if (col < first || col > last) return undefined;
  const dataIndex = row - banding.headerRow + 1; // header is 1-based, so row index == headerRow is data row 1
  if (dataIndex < 1) return undefined;
  return dataIndex % 2 === 1 ? banding.oddFill : banding.evenFill;
}

function excelValue(value: CellValue | { error: string }): ExcelJS.CellValue {
  if (value === null || value === undefined) return null;
  if (isErrorValue(value)) return { error: value.error as ExcelJS.CellErrorValue["error"] };
  return value;
}

export async function exportWorkbookToXlsx(
  workbook: Workbook,
  getValue?: GetValue,
): Promise<ArrayBuffer> {
  const book = new ExcelJS.Workbook();
  book.creator = "CampnAi";
  book.created = new Date();
  const usedNames = new Set<string>();

  for (const sheet of workbook.sheets) {
    const ws = book.addWorksheet(sanitizeSheetName(sheet.name, usedNames));
    const { lastRow, lastCol } = usedBounds(sheet);
    const bandLastRow = Math.max(lastRow, sheet.banding ? sheet.banding.headerRow - 1 : -1);

    // Column widths and column default styles.
    for (const [key, width] of Object.entries(sheet.colWidths)) {
      const col = Number(key);
      if (Number.isInteger(col) && col >= 0 && width > 0) {
        ws.getColumn(col + 1).width = Math.round((width / PX_PER_CHAR) * 100) / 100;
      }
    }
    for (const [letters, style] of Object.entries(sheet.columnStyles)) {
      const col = lettersToCol(letters);
      if (col < 0) continue;
      ws.getColumn(col + 1).style = styleToExcel(style) as ExcelJS.Style;
    }

    // Row heights.
    for (const [key, height] of Object.entries(sheet.rowHeights)) {
      const row = Number(key);
      if (Number.isInteger(row) && row >= 0 && height > 0) {
        ws.getRow(row + 1).height = Math.round(height * PT_PER_PX * 100) / 100;
      }
    }

    // Cells: values, formulas, and materialized styles.
    const styledColumns = Object.keys(sheet.columnStyles)
      .map((letters) => lettersToCol(letters))
      .filter((c) => c >= 0);
    const positions = new Set<string>(Object.keys(sheet.cells));
    for (const col of styledColumns) {
      for (let row = 0; row <= lastRow; row++) positions.add(cellKey(row, col));
    }
    if (sheet.banding) {
      const first = lettersToCol(sheet.banding.firstColumn);
      const last = lettersToCol(sheet.banding.lastColumn);
      for (let row = sheet.banding.headerRow; row <= bandLastRow; row++) {
        for (let col = first; col <= last; col++) positions.add(cellKey(row, col));
      }
    }

    for (const key of positions) {
      const ref = parseKey(key);
      if (!ref) continue;
      const cell = sheet.cells[key] ?? {};
      const target = ws.getCell(ref.row + 1, ref.col + 1);

      if (cell.f !== undefined) {
        const result = resolvedValue(sheet, ref.row, ref.col, cell, getValue);
        const formulaValue: ExcelJS.CellFormulaValue = {
          formula: cell.f.replace(/^=/, ""),
          date1904: false,
        };
        if (result !== null && result !== undefined) {
          formulaValue.result = excelValue(result) as ExcelJS.CellFormulaValue["result"];
        }
        target.value = formulaValue;
      } else if (cell.v !== undefined && cell.v !== null) {
        target.value = cell.v;
      }

      const band = bandingFillFor(sheet, ref.row, ref.col);
      const colStyle = sheet.columnStyles[colToLetters(ref.col)];
      const style = mergeStyles(colStyle, band ? { fill: band } : undefined, cell.s);
      if (style) {
        const excelStyle = styleToExcel(style);
        if (excelStyle.font) target.font = excelStyle.font as ExcelJS.Font;
        if (excelStyle.fill) target.fill = excelStyle.fill;
        if (excelStyle.alignment) target.alignment = excelStyle.alignment as ExcelJS.Alignment;
        if (excelStyle.numFmt) target.numFmt = excelStyle.numFmt;
        if (excelStyle.border) target.border = excelStyle.border as ExcelJS.Borders;
      }
    }

    // Merges.
    for (const merge of sheet.merges) {
      const range = parseRange(merge);
      if (!range || (range.r1 === range.r2 && range.c1 === range.c2)) continue;
      try {
        ws.mergeCells(range.r1 + 1, range.c1 + 1, range.r2 + 1, range.c2 + 1);
      } catch {
        // Overlapping merges are skipped rather than failing the whole export.
      }
    }

    // Freeze panes.
    if (sheet.freeze.rows > 0 || sheet.freeze.cols > 0) {
      ws.views = [
        {
          state: "frozen",
          xSplit: sheet.freeze.cols,
          ySplit: sheet.freeze.rows,
          topLeftCell: toA1(sheet.freeze.rows, sheet.freeze.cols),
        },
      ];
    }

    // Conditional formats.
    let priority = 1;
    for (const rule of sheet.conditionalFormats) {
      const range = parseRange(rule.range, sheet);
      if (!range) continue;
      const expression = conditionToExpression(rule, range);
      if (!expression) continue;
      ws.addConditionalFormatting({
        ref: rangeToA1(range),
        rules: [
          {
            type: "expression",
            priority: priority++,
            formulae: [expression],
            style: cfStyleToExcel(rule.style),
          },
        ],
      });
    }

    // Data validations.
    for (const rule of sheet.validations) {
      const range = parseRange(rule.range, sheet);
      if (!range) continue;
      const validation = validationToExcel(rule);
      if (!validation) continue;
      (ws as unknown as WorksheetWithValidations).dataValidations.add(rangeToA1(range), validation);
    }

    // Autofilter on the filter header row.
    if (sheet.filter) {
      const lastFilterCol = Math.max(lastCol, 0);
      ws.autoFilter = `${toA1(sheet.filter.headerRow - 1, 0)}:${toA1(sheet.filter.headerRow - 1, lastFilterCol)}`;
    }
  }

  if (workbook.sheets.length === 0) {
    book.addWorksheet("Sheet1");
  }

  const buffer = await book.xlsx.writeBuffer();
  return toArrayBuffer(buffer);
}

function toArrayBuffer(buffer: unknown): ArrayBuffer {
  if (buffer instanceof ArrayBuffer) return buffer;
  if (ArrayBuffer.isView(buffer)) {
    const view = buffer as ArrayBufferView;
    const copy = new Uint8Array(view.byteLength);
    copy.set(new Uint8Array(view.buffer, view.byteOffset, view.byteLength));
    return copy.buffer;
  }
  throw new Error("Unexpected buffer type from Excel writer.");
}

function validationToExcel(rule: ValidationRule): ExcelJS.DataValidation | null {
  const base = {
    allowBlank: true,
    showErrorMessage: true,
    errorStyle: rule.strict ? "stop" : "warning",
    ...(rule.message ? { error: rule.message, errorTitle: "Invalid value" } : {}),
  };
  if (rule.type === "list") {
    const values = (rule.values ?? []).map((v) => v.replace(/"/g, "").replace(/,/g, " "));
    if (!values.length) return null;
    return { ...base, type: "list", formulae: [`"${values.join(",")}"`] };
  }
  const type =
    rule.type === "wholeNumber" ? "whole"
    : rule.type === "decimal" ? "decimal"
    : rule.type === "date" ? "date"
    : "textLength";
  const toFormula = (n: number) =>
    type === "date" ? new Date((n - EXCEL_EPOCH_OFFSET_DAYS) * MS_PER_DAY) : n;
  if (rule.min !== undefined && rule.max !== undefined) {
    return { ...base, type, operator: "between", formulae: [toFormula(rule.min), toFormula(rule.max)] };
  }
  if (rule.min !== undefined) {
    return { ...base, type, operator: "greaterThanOrEqual", formulae: [toFormula(rule.min)] };
  }
  if (rule.max !== undefined) {
    return { ...base, type, operator: "lessThanOrEqual", formulae: [toFormula(rule.max)] };
  }
  return null;
}

// ---------------------------------------------------------------------------
// Import

function plainValue(value: ExcelJS.CellValue, numFmt: string | undefined): {
  v: CellValue;
  f?: string;
  dateFmt?: string;
} {
  if (value === null || value === undefined) return { v: null };
  if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") {
    return { v: value };
  }
  if (value instanceof Date) {
    const hasDateFmt = numFmt && numFmt !== "General";
    return { v: dateToSerial(value), dateFmt: hasDateFmt ? undefined : "yyyy-mm-dd" };
  }
  if (typeof value === "object") {
    if ("richText" in value && Array.isArray(value.richText)) {
      return { v: value.richText.map((part) => part.text).join("") };
    }
    if ("hyperlink" in value) {
      const text = (value as ExcelJS.CellHyperlinkValue).text;
      return { v: typeof text === "string" ? text : String(value.hyperlink ?? "") };
    }
    if ("error" in value) {
      return { v: String((value as ExcelJS.CellErrorValue).error) };
    }
    if ("formula" in value || "sharedFormula" in value) {
      const result = (value as ExcelJS.CellFormulaValue).result;
      let v: CellValue = null;
      if (result instanceof Date) v = dateToSerial(result);
      else if (typeof result === "object" && result !== null && "error" in result) v = String(result.error);
      else if (result !== undefined) v = result as CellValue;
      return { v };
    }
  }
  return { v: String(value) };
}

function uniqueName(name: string, used: Set<string>): string {
  const base = name.trim() || "Sheet";
  let candidate = base;
  let n = 2;
  while (used.has(candidate.toLowerCase())) candidate = `${base} (${n++})`;
  used.add(candidate.toLowerCase());
  return candidate;
}

function firstRange(ref: string): RangeRef | null {
  const first = ref.trim().split(/\s+/)[0] ?? "";
  return parseRange(first);
}

export async function importXlsx(data: ArrayBuffer): Promise<Sheet[]> {
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(data);
  const sheets: Sheet[] = [];
  const usedNames = new Set<string>();

  book.eachSheet((ws) => {
    const sheet = emptySheet(uniqueName(ws.name, usedNames));
    let maxRow = -1;
    let maxCol = -1;

    ws.eachRow({ includeEmpty: true }, (row, rowNumber) => {
      const r = rowNumber - 1;
      if (r >= MAX_ROWS) return;
      if (row.height && row.height > 0) {
        sheet.rowHeights[String(r)] = Math.round(row.height / PT_PER_PX);
      }
      row.eachCell({ includeEmpty: true }, (excelCell, colNumber) => {
        const c = colNumber - 1;
        if (c >= MAX_COLS) return;
        if (excelCell.isMerged && excelCell.master !== excelCell) return;
        const numFmt = excelCell.numFmt;
        const { v, dateFmt } = plainValue(excelCell.value, numFmt);
        const cell: Cell = {};
        if (excelCell.type === ExcelJS.ValueType.Formula) {
          const formula = excelCell.formula;
          if (formula) cell.f = `=${formula}`;
        }
        if (v !== null && v !== "") cell.v = v;
        const style = styleFromExcel(excelCell.style);
        const merged = dateFmt ? { ...(style ?? {}), numFmt: dateFmt } : style;
        if (merged && Object.keys(merged).length) cell.s = merged;
        if (cell.v === undefined && cell.f === undefined && !cell.s) return;
        sheet.cells[cellKey(r, c)] = cell;
        if (cell.v !== undefined || cell.f !== undefined) {
          if (r > maxRow) maxRow = r;
          if (c > maxCol) maxCol = c;
        }
      });
    });

    // Column widths.
    const columnCount = Math.min(ws.columnCount, MAX_COLS);
    for (let c = 0; c < columnCount; c++) {
      const width = ws.getColumn(c + 1).width;
      if (width && width > 0) sheet.colWidths[String(c)] = Math.round(width * PX_PER_CHAR);
    }

    // Merges.
    const merges = (ws.model as { merges?: string[] }).merges ?? [];
    for (const merge of merges) {
      const range = parseRange(merge);
      if (range && range.r2 < MAX_ROWS && range.c2 < MAX_COLS) sheet.merges.push(rangeToA1(range));
    }

    // Freeze panes.
    const view = ws.views?.[0] as Partial<ExcelJS.WorksheetViewFrozen> | undefined;
    if (view?.state === "frozen") {
      sheet.freeze = { rows: view.ySplit ?? 0, cols: view.xSplit ?? 0 };
    }

    // Conditional formats.
    const cfs = (ws as unknown as { conditionalFormattings?: ExcelJS.ConditionalFormattingOptions[] })
      .conditionalFormattings ?? [];
    for (const cf of cfs) {
      const range = firstRange(cf.ref);
      if (!range) continue;
      for (const rule of cf.rules ?? []) {
        const parsed = cfRuleFromExcel(rule);
        if (!parsed) continue;
        sheet.conditionalFormats.push({
          id: newId(),
          range: rangeToA1(range),
          condition: parsed.condition,
          ...(parsed.testColumn ? { testColumn: parsed.testColumn } : {}),
          style: cfStyleFromExcel(rule.style),
        });
      }
    }

    // Data validations: cells sharing one validation object came from one range.
    const dvModel = (ws as unknown as WorksheetWithValidations).dataValidations?.model ?? {};
    const groups = new Map<ExcelJS.DataValidation, RangeRef>();
    for (const [address, dv] of Object.entries(dvModel)) {
      if (!dv) continue;
      const range = parseRange(address);
      if (!range) continue;
      const existing = groups.get(dv);
      groups.set(
        dv,
        existing
          ? {
              r1: Math.min(existing.r1, range.r1),
              c1: Math.min(existing.c1, range.c1),
              r2: Math.max(existing.r2, range.r2),
              c2: Math.max(existing.c2, range.c2),
            }
          : range,
      );
    }
    for (const [dv, range] of groups) {
      const rule = validationFromExcel(dv, rangeToA1(range));
      if (rule) sheet.validations.push(rule);
    }

    // Autofilter becomes an empty filter on its header row.
    const autoFilter = ws.autoFilter;
    if (typeof autoFilter === "string") {
      const range = parseRange(autoFilter);
      if (range) sheet.filter = { headerRow: range.r1 + 1, conditions: [] };
    }

    sheet.rowCount = Math.min(MAX_ROWS, Math.max(MIN_ROWS, maxRow + 1 + ROW_HEADROOM));
    sheet.colCount = Math.min(MAX_COLS, Math.max(MIN_COLS, maxCol + 1 + COL_HEADROOM));
    sheets.push(sheet);
  });

  return sheets;
}

function validationFromExcel(dv: ExcelJS.DataValidation, range: string): ValidationRule | null {
  const strict = !dv.errorStyle || dv.errorStyle === "stop";
  const message = typeof dv.error === "string" && dv.error ? dv.error : undefined;
  const base = { id: newId(), range, strict, ...(message ? { message } : {}) };
  const toNumber = (value: unknown): number | undefined => {
    if (value instanceof Date) return dateToSerial(value);
    const n = typeof value === "number" ? value : Number(value);
    return Number.isFinite(n) ? n : undefined;
  };
  if (dv.type === "list") {
    const formula = String(dv.formulae?.[0] ?? "");
    if (!/^".*"$/.test(formula)) return null; // range-based lists are not supported
    const values = formula
      .slice(1, -1)
      .split(",")
      .map((v) => v.trim())
      .filter(Boolean);
    return values.length ? { ...base, type: "list", values } : null;
  }
  const typeMap: Partial<Record<ExcelJS.DataValidation["type"], ValidationRule["type"]>> = {
    whole: "wholeNumber",
    decimal: "decimal",
    date: "date",
    textLength: "textLength",
  };
  const type = typeMap[dv.type];
  if (!type) return null;
  const a = toNumber(dv.formulae?.[0]);
  const b = toNumber(dv.formulae?.[1]);
  const operator = dv.operator ?? "between";
  if (operator === "between" && a !== undefined && b !== undefined) {
    return { ...base, type, min: a, max: b };
  }
  if ((operator === "greaterThanOrEqual" || operator === "greaterThan") && a !== undefined) {
    return { ...base, type, min: a };
  }
  if ((operator === "lessThanOrEqual" || operator === "lessThan") && a !== undefined) {
    return { ...base, type, max: a };
  }
  return null;
}

// ---------------------------------------------------------------------------
// CSV

export function exportSheetToCsv(sheet: Sheet, getValue?: GetValue): string {
  const { lastRow, lastCol } = usedBounds(sheet, false);
  if (lastRow < 0 || lastCol < 0) return "";
  const rows: string[][] = [];
  for (let r = 0; r <= lastRow; r++) {
    const line: string[] = [];
    for (let c = 0; c <= lastCol; c++) {
      const cell = sheet.cells[cellKey(r, c)];
      if (!cell) {
        line.push("");
        continue;
      }
      const value = resolvedValue(sheet, r, c, cell, getValue);
      if (isErrorValue(value)) line.push(value.error);
      else if (value === null || value === undefined) line.push("");
      else if (typeof value === "boolean") line.push(value ? "TRUE" : "FALSE");
      else if (typeof value === "number" && isDateFormat(cell.s?.numFmt ?? sheet.columnStyles?.[colToLetters(c)]?.numFmt)) {
        // Dates are numbers inside the sheet; write them as dates, not serial numbers.
        line.push(formatCellValue(value, cell.s?.numFmt ?? sheet.columnStyles?.[colToLetters(c)]?.numFmt));
      } else line.push(String(value));
    }
    rows.push(line);
  }
  return Papa.unparse(rows, { newline: "\r\n" });
}

function safeCsvFileName(name: string): string {
  return name.replace(/[<>:"/\\|?*\u0000-\u001F]/g, "-").trim().replace(/[. ]+$/g, "") || "Sheet";
}

export async function exportWorkbookToCsvZip(
  workbook: Workbook,
  getValue?: GetValue,
): Promise<ArrayBuffer> {
  if (!workbook.sheets.length) throw new Error("The workbook has no sheets to download.");
  const { default: JSZip } = await import("jszip");
  const zip = new JSZip();
  const usedNames = new Set<string>();

  for (const sheet of workbook.sheets) {
    const baseName = safeCsvFileName(sheet.name);
    let fileName = baseName;
    for (let suffix = 2; usedNames.has(fileName.toLowerCase()); suffix++) {
      fileName = `${baseName} (${suffix})`;
    }
    usedNames.add(fileName.toLowerCase());
    zip.file(`${fileName}.csv`, `\uFEFF${exportSheetToCsv(sheet, getValue)}`);
  }

  return zip.generateAsync({ type: "arraybuffer" });
}

const PLAIN_NUMBER = /^-?(0|[1-9]\d*)(\.\d+)?$/;
const ISO_DATE = /^\d{4}-\d{2}-\d{2}$/;

function csvCellValue(text: string): CellValue {
  if (PLAIN_NUMBER.test(text) && text.replace(/[-.]/g, "").length <= 15) {
    const n = Number(text);
    if (Number.isFinite(n)) return n;
  }
  return text;
}

export function csvToSheet(name: string, rows: string[][]): Sheet {
  const sheet = emptySheet(name);
  const rowLimit = Math.min(rows.length, MAX_ROWS);
  let maxCol = -1;
  for (let r = 0; r < rowLimit; r++) {
    const row = rows[r] ?? [];
    const colLimit = Math.min(row.length, MAX_COLS);
    for (let c = 0; c < colLimit; c++) {
      const text = row[c] ?? "";
      if (text === "") continue;
      // Header row stays text exactly as written. ISO dates (2026-02-10) become real
      // dates shown the same way, so sorting, filters, formulas and rules treat them as dates.
      const isoDate = r > 0 && ISO_DATE.test(text) ? parseDateString(text) : null;
      sheet.cells[cellKey(r, c)] = isoDate !== null
        ? { v: isoDate, s: { numFmt: "yyyy-mm-dd" } }
        : { v: r === 0 ? text : csvCellValue(text) };
      if (c > maxCol) maxCol = c;
    }
  }
  sheet.rowCount = Math.min(MAX_ROWS, Math.max(MIN_ROWS, rowLimit + ROW_HEADROOM));
  sheet.colCount = Math.min(MAX_COLS, Math.max(MIN_COLS, maxCol + 1 + COL_HEADROOM));
  return sheet;
}

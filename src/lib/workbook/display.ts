// Computes what each cell shows: value text, merged style (column style,
// alternating rows, cell style, conditional formatting) and which rows a
// filter hides. Used by the grid and by the Excel exporter's value callback.

import { colToLetters, lettersToCol, parseRange, rangeContains, type RangeRef } from "./address.ts";
import { createCalculator, isFormulaError, translateFormula, type FormulaValue } from "./formula.ts";
import { cellText, getCell, usedRange } from "./model.ts";
import { formatCellValue, parseDateString, parseNumberString } from "./numfmt.ts";
import type { CellStyle, CellValue, Condition, ConditionalRule, Sheet, Workbook } from "./types.ts";

export type CellDisplay = {
  text: string;
  style: CellStyle | undefined;
  isNumber: boolean;
  isError: boolean;
};

export type SheetView = {
  calculator: ReturnType<typeof createCalculator>;
  value(row: number, col: number): FormulaValue;
  display(row: number, col: number): CellDisplay;
  /** Rows hidden by the active filter. */
  hiddenRows: Set<number>;
};

function toComparable(value: FormulaValue): number | string | null {
  if (value === null || value === "" || isFormulaError(value)) return null;
  if (typeof value === "boolean") return value ? "true" : "false";
  return value;
}

/**
 * Reads numbers, numbers written as text ("1,200", "₹500") and dates written as
 * text ("2026-02-10", "10 Feb 2026") so comparisons work on imported CSV data,
 * where dates stay text. Dates become Excel serial numbers, like real date cells.
 */
function asNumber(value: FormulaValue | string | number | undefined): number | null {
  if (typeof value === "number") return value;
  if (typeof value !== "string" || value.trim() === "") return null;
  if (Number.isFinite(Number(value))) return Number(value);
  return parseDateString(value) ?? parseNumberString(value);
}

export function testCondition(
  condition: Condition,
  value: FormulaValue,
  stats?: () => { numbers: number[]; counts: Map<string, number>; average: number },
): boolean {
  const comparable = toComparable(value);
  const text = comparable === null ? "" : String(comparable).toLowerCase();
  const target = condition.value === undefined ? "" : String(condition.value).toLowerCase();
  const n = asNumber(value);
  const tn = asNumber(condition.value);
  switch (condition.kind) {
    case "blank":
      return comparable === null;
    case "notBlank":
      return comparable !== null;
    case "equals":
      return n !== null && tn !== null ? n === tn : text === target;
    case "notEquals":
      return n !== null && tn !== null ? n !== tn : text !== target;
    case "contains":
      return comparable !== null && text.includes(target);
    case "notContains":
      return !text.includes(target);
    case "startsWith":
      return comparable !== null && text.startsWith(target);
    case "greaterThan":
      return n !== null && tn !== null && n > tn;
    case "greaterThanOrEqual":
      return n !== null && tn !== null && n >= tn;
    case "lessThan":
      return n !== null && tn !== null && n < tn;
    case "lessThanOrEqual":
      return n !== null && tn !== null && n <= tn;
    case "between": {
      const t2 = asNumber(condition.value2);
      return n !== null && tn !== null && t2 !== null && n >= Math.min(tn, t2) && n <= Math.max(tn, t2);
    }
    case "duplicate":
    case "unique": {
      if (comparable === null || !stats) return false;
      const count = stats().counts.get(text) ?? 0;
      return condition.kind === "duplicate" ? count > 1 : count === 1;
    }
    case "top":
    case "bottom": {
      if (n === null || !stats) return false;
      const sorted = stats().numbers;
      const k = Math.min(sorted.length, Math.max(1, condition.count ?? 10));
      if (!sorted.length) return false;
      return condition.kind === "top" ? n >= sorted[sorted.length - k] : n <= sorted[k - 1];
    }
    case "aboveAverage":
      return n !== null && !!stats && n > stats().average;
    case "belowAverage":
      return n !== null && !!stats && n < stats().average;
    default:
      return false;
  }
}

function isTruthy(value: FormulaValue) {
  if (isFormulaError(value)) return false;
  if (typeof value === "number") return value !== 0;
  if (typeof value === "boolean") return value;
  if (typeof value === "string") return value.toUpperCase() === "TRUE";
  return false;
}

export function bandFill(sheet: Sheet, row: number, col: number, used?: RangeRef | null): string | undefined {
  const banding = sheet.banding;
  if (!banding) return undefined;
  const first = lettersToCol(banding.firstColumn);
  const last = lettersToCol(banding.lastColumn);
  if (col < first || col > last || row < banding.headerRow) return undefined;
  const bounds = used === undefined ? usedRange(sheet) : used;
  if (bounds && row > bounds.r2) return undefined;
  const dataIndex = row - banding.headerRow + 1;
  return dataIndex % 2 === 1 ? banding.oddFill : banding.evenFill;
}

type CompiledRule = {
  rule: ConditionalRule;
  range: RangeRef;
  testCol: number | null;
  stats?: () => { numbers: number[]; counts: Map<string, number>; average: number };
};

export function buildSheetView(workbook: Workbook, sheet: Sheet, calculator = createCalculator(workbook)): SheetView {
  const bounds = { rowCount: sheet.rowCount, colCount: sheet.colCount };
  const used = sheet.banding ? usedRange(sheet) : null;
  const value = (row: number, col: number): FormulaValue => {
    const cell = getCell(sheet, row, col);
    if (!cell) return null;
    if (cell.f) return calculator.getValue(sheet.id, row, col);
    return (cell.v ?? null) as FormulaValue;
  };

  const rules: CompiledRule[] = [];
  for (const rule of sheet.conditionalFormats) {
    const range = parseRange(rule.range, bounds);
    if (!range) continue;
    const testCol = rule.testColumn ? lettersToCol(rule.testColumn) : null;
    let cache: ReturnType<NonNullable<CompiledRule["stats"]>> | null = null;
    const stats = () => {
      if (cache) return cache;
      const numbers: number[] = [];
      const counts = new Map<string, number>();
      const cols = testCol !== null ? [testCol] : Array.from({ length: range.c2 - range.c1 + 1 }, (_, i) => range.c1 + i);
      const lastRow = Math.min(range.r2, usedRange(sheet)?.r2 ?? range.r2);
      for (let row = range.r1; row <= lastRow; row++) {
        for (const col of cols) {
          const v = toComparable(value(row, col));
          if (v === null) continue;
          const key = String(v).toLowerCase();
          counts.set(key, (counts.get(key) ?? 0) + 1);
          if (typeof v === "number") numbers.push(v);
        }
      }
      numbers.sort((a, b) => a - b);
      const average = numbers.length ? numbers.reduce((a, b) => a + b, 0) / numbers.length : 0;
      cache = { numbers, counts, average };
      return cache;
    };
    rules.push({ rule, range, testCol, stats });
  }

  const conditionalStyle = (row: number, col: number): CellStyle | undefined => {
    let style: CellStyle | undefined;
    for (const compiled of rules) {
      if (!rangeContains(compiled.range, row, col)) continue;
      const { rule } = compiled;
      let hit: boolean;
      if (rule.condition.kind === "formula" && rule.condition.formula) {
        const f = translateFormula(rule.condition.formula, row - compiled.range.r1, col - compiled.range.c1);
        hit = isTruthy(calculator.evaluate(sheet.id, f, { row, col }));
      } else {
        const testValue = value(row, compiled.testCol ?? col);
        hit = testCondition(rule.condition, testValue, compiled.stats);
      }
      if (hit) style = { ...(style ?? {}), ...rule.style };
    }
    return style;
  };

  const display = (row: number, col: number): CellDisplay => {
    const cell = getCell(sheet, row, col);
    const columnStyle = sheet.columnStyles[colToLetters(col)];
    const band = bandFill(sheet, row, col, used);
    let style: CellStyle | undefined = columnStyle;
    if (band && !(cell?.s?.fill)) style = { ...(style ?? {}), fill: band };
    if (cell?.s) style = { ...(style ?? {}), ...cell.s };
    const cf = rules.length ? conditionalStyle(row, col) : undefined;
    if (cf) style = { ...(style ?? {}), ...cf };
    const v = cell ? value(row, col) : null;
    if (isFormulaError(v)) return { text: v.error, style, isNumber: false, isError: true };
    return {
      text: formatCellValue(v as CellValue, style?.numFmt),
      style,
      isNumber: typeof v === "number",
      isError: false,
    };
  };

  const hiddenRows = new Set<number>();
  if (sheet.filter && sheet.filter.conditions.length) {
    const lastRow = usedRange(sheet)?.r2 ?? -1;
    const start = sheet.filter.headerRow; // 0-based index of the first data row
    const statsFor = sheet.filter.conditions.map((condition) => {
      const col = lettersToCol(condition.column);
      let cache: ReturnType<NonNullable<CompiledRule["stats"]>> | null = null;
      return () => {
        if (cache) return cache;
        const numbers: number[] = [];
        const counts = new Map<string, number>();
        for (let r = start; r <= lastRow; r++) {
          const x = toComparable(value(r, col));
          if (x === null) continue;
          const key = String(x).toLowerCase();
          counts.set(key, (counts.get(key) ?? 0) + 1);
          if (typeof x === "number") numbers.push(x);
        }
        numbers.sort((a, b) => a - b);
        cache = { numbers, counts, average: numbers.length ? numbers.reduce((a, b) => a + b, 0) / numbers.length : 0 };
        return cache;
      };
    });
    for (let row = start; row <= lastRow; row++) {
      const visible = sheet.filter.conditions.every((condition, index) => {
        const v = value(row, lettersToCol(condition.column));
        if (condition.values?.length) {
          const text = cellText(isFormulaError(v) ? null : (v as CellValue)).toLowerCase();
          return condition.values.some((x) => x.toLowerCase() === text);
        }
        return testCondition(condition, v, statsFor[index]);
      });
      if (!visible) hiddenRows.add(row);
    }
  }

  return { calculator, value, display, hiddenRows };
}

// Shared workbook model used by the sheet UI, the AI tool engine (server and
// browser), formula evaluation, and Excel import/export. Keep it plain JSON so
// it can be stored, sent over the network, and replayed deterministically.

export type CellValue = string | number | boolean | null;

export type BorderStyle = "thin" | "medium" | "thick" | "dashed" | "dotted" | "double";

export type Border = { style: BorderStyle; color: string };

export type HorizontalAlign = "left" | "center" | "right";
export type VerticalAlign = "top" | "middle" | "bottom";

export type CellStyle = {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontFamily?: string;
  /** Points. */
  fontSize?: number;
  /** #RRGGBB */
  color?: string;
  /** Background fill, #RRGGBB */
  fill?: string;
  hAlign?: HorizontalAlign;
  vAlign?: VerticalAlign;
  wrap?: boolean;
  /** Excel number format code, e.g. "$#,##0.00", "0.0%", "dd-mmm-yyyy". */
  numFmt?: string;
  borderTop?: Border;
  borderRight?: Border;
  borderBottom?: Border;
  borderLeft?: Border;
};

export type Cell = {
  /** Literal value. Dates are stored as Excel serial numbers with a date numFmt. */
  v?: CellValue;
  /** Formula including the leading "=", e.g. "=SUM(B2:B10)". */
  f?: string;
  s?: CellStyle;
};

export type ConditionKind =
  | "equals"
  | "notEquals"
  | "contains"
  | "notContains"
  | "startsWith"
  | "greaterThan"
  | "greaterThanOrEqual"
  | "lessThan"
  | "lessThanOrEqual"
  | "between"
  | "blank"
  | "notBlank"
  | "duplicate"
  | "unique"
  | "top"
  | "bottom"
  | "aboveAverage"
  | "belowAverage"
  | "formula";

export type Condition = {
  kind: ConditionKind;
  /** Comparison value(s). Text comparisons are case-insensitive. */
  value?: string | number;
  value2?: string | number;
  /** For top/bottom: how many items. */
  count?: number;
  /** For "formula": formula relative to the first cell of the range, e.g. "=$D2=\"Pending\"". */
  formula?: string;
};

export type ConditionalRule = {
  id: string;
  /** A1 range the style applies to, e.g. "A2:H200". */
  range: string;
  condition: Condition;
  /**
   * Optional column letter whose cell (in the same row) is tested instead of
   * each cell itself, so a whole row can be highlighted based on one column.
   */
  testColumn?: string;
  style: Pick<CellStyle, "bold" | "italic" | "underline" | "strike" | "color" | "fill">;
};

export type ValidationRule = {
  id: string;
  range: string;
  type: "list" | "wholeNumber" | "decimal" | "date" | "textLength";
  /** For "list". */
  values?: string[];
  min?: number;
  max?: number;
  /** Reject invalid input (true) or only warn (false). */
  strict: boolean;
  message?: string;
};

export type FilterCondition = {
  /** Column letter. */
  column: string;
  kind: ConditionKind;
  value?: string | number;
  value2?: string | number;
  /** For list filters: keep rows whose value is one of these. */
  values?: string[];
};

export type SheetFilter = {
  /** Header row number (1-based). Rows below it are filtered. */
  headerRow: number;
  conditions: FilterCondition[];
};

export type Banding = {
  /** Header row number (1-based); banding applies to rows below it. */
  headerRow: number;
  /** First and last banded column letters. */
  firstColumn: string;
  lastColumn: string;
  evenFill: string;
  oddFill: string;
};

export type Sheet = {
  id: string;
  name: string;
  /** Keyed by A1 address, e.g. "B3". */
  cells: Record<string, Cell>;
  rowCount: number;
  colCount: number;
  /** Column widths in pixels, keyed by 0-based column index. */
  colWidths: Record<string, number>;
  /** Row heights in pixels, keyed by 0-based row index. */
  rowHeights: Record<string, number>;
  /** Default style per column letter, applied under explicit cell styles (also to new rows). */
  columnStyles: Record<string, CellStyle>;
  /** Merged ranges in A1 notation, e.g. "A1:D1". */
  merges: string[];
  freeze: { rows: number; cols: number };
  conditionalFormats: ConditionalRule[];
  validations: ValidationRule[];
  filter: SheetFilter | null;
  banding: Banding | null;
};

export type TemplateColumn = {
  name: string;
  width?: number;
  headerStyle?: CellStyle;
  cellStyle?: CellStyle;
  /** Formula pattern written for the first data row, e.g. "=C2*D2". */
  formula?: string;
};

export type Template = {
  id: string;
  name: string;
  description?: string;
  /** 1-based header row in the template. */
  headerRow: number;
  headerHeight?: number;
  columns: TemplateColumn[];
  freeze: { rows: number; cols: number };
  banding: { evenFill: string; oddFill: string } | null;
  /** Rules expressed against column names so they can be re-targeted. */
  conditionalFormats: Array<{
    columnName: string;
    /** Highlight the whole row (true) or only the column cell. */
    wholeRow: boolean;
    condition: Condition;
    style: ConditionalRule["style"];
  }>;
  validations: Array<{
    columnName: string;
    type: ValidationRule["type"];
    values?: string[];
    min?: number;
    max?: number;
    strict: boolean;
  }>;
  /** Rows above the header (titles, notes), stored as cells relative to A1. */
  titleCells: Record<string, Cell>;
  titleMerges: string[];
  createdAt: string;
};

export type Workbook = {
  version: 1;
  id: string;
  name: string;
  sheets: Sheet[];
  activeSheetId: string;
  templates: Template[];
  /** Template applied automatically to newly imported sheets. */
  defaultTemplateId: string | null;
  updatedAt: string;
};

export type WorkbookFileRecord = {
  id: string;
  name: string;
  kind: "csv" | "xlsx" | "xlsm";
  sizeBytes: number;
  sheetIds: string[];
  uploadedAt: string;
  contentHash?: string;
  contentStored?: boolean;
  workspaceScope?: "personal" | "shared";
  /** Set on team files copied from a member's drafts with Go live: who and when, last time. */
  publishedBy?: string;
  publishedAt?: string;
  /** When the file first went live; differs from publishedAt once it has been updated. */
  firstPublishedAt?: string;
  /** On a member's draft: when it last went live. */
  liveAt?: string;
  /** Who added the file, set by the server. */
  uploadedBy?: string;
};

export const DEFAULT_COL_WIDTH = 110;
export const DEFAULT_ROW_HEIGHT = 26;
export const MIN_ROWS = 50;
export const MIN_COLS = 12;
export const MAX_ROWS = 100_000;
export const MAX_COLS = 400;

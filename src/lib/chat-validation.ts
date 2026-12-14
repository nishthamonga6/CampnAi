export type ChatMessage = {
  role: "user" | "assistant";
  content: string;
};

type NumericSummary = {
  min: number;
  max: number;
  average: number;
};

type ColumnProfile = {
  column: string;
  populatedRows: number;
  distinctValues: number;
  commonValues: Array<{ value: string; count: number }>;
  examples: string[];
  numericSummary?: NumericSummary;
};

export type ChatContext = {
  totalRows: number;
  totalColumns: number;
  columns: string[];
  columnProfiles: ColumnProfile[];
  evidenceRows: Array<{ csvRow: number; values: Record<string, string> }>;
};

export type ValidationResult<T> =
  | { valid: true; value: T }
  | { valid: false; reason: string };

const MAX_HISTORY_MESSAGES = 6;
const MAX_USER_MESSAGE_LENGTH = 1200;
const MAX_ASSISTANT_MESSAGE_LENGTH = 12_000;
const MAX_CONTEXT_ROWS = 20;
const MAX_CONTEXT_COLUMNS = 30;
const MAX_CONTEXT_CELL_LENGTH = 180;
const MAX_DISTINCT_VALUES = 5000;

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function isIntegerBetween(
  value: unknown,
  min: number,
  max: number,
): value is number {
  return (
    typeof value === "number" &&
    Number.isSafeInteger(value) &&
    value >= min &&
    value <= max
  );
}

function isFiniteNumber(value: unknown): value is number {
  return typeof value === "number" && Number.isFinite(value);
}

export function parseChatHistory(
  value: unknown,
): ValidationResult<ChatMessage[]> {
  if (value === null || value === undefined) {
    return { valid: true, value: [] };
  }
  if (!Array.isArray(value)) {
    return { valid: false, reason: "history-not-array" };
  }
  if (value.length > MAX_HISTORY_MESSAGES) {
    return { valid: false, reason: "history-too-many-messages" };
  }

  const messages: ChatMessage[] = [];
  for (const [index, rawMessage] of value.entries()) {
    if (!isRecord(rawMessage)) {
      return { valid: false, reason: "history-message-not-object" };
    }

    const expectedRole = index % 2 === 0 ? "user" : "assistant";
    if (rawMessage.role !== expectedRole) {
      return { valid: false, reason: "history-role-sequence-invalid" };
    }
    if (
      typeof rawMessage.content !== "string" ||
      rawMessage.content.trim().length === 0
    ) {
      return { valid: false, reason: "history-content-invalid" };
    }

    const maxLength =
      rawMessage.role === "user"
        ? MAX_USER_MESSAGE_LENGTH
        : MAX_ASSISTANT_MESSAGE_LENGTH;
    if (rawMessage.content.length > maxLength) {
      return { valid: false, reason: "history-content-too-long" };
    }

    messages.push({
      role: expectedRole,
      content: rawMessage.content,
    });
  }

  if (messages.length % 2 !== 0) {
    return { valid: false, reason: "history-turn-incomplete" };
  }

  return { valid: true, value: messages };
}

function parseColumnProfile(
  value: unknown,
  expectedColumn: string,
  totalRows: number,
): ColumnProfile | null {
  if (
    !isRecord(value) ||
    value.column !== expectedColumn ||
    !isIntegerBetween(value.populatedRows, 0, totalRows) ||
    !isIntegerBetween(
      value.distinctValues,
      0,
      Math.min(totalRows, MAX_DISTINCT_VALUES),
    ) ||
    !Array.isArray(value.commonValues) ||
    value.commonValues.length > 6 ||
    !Array.isArray(value.examples) ||
    value.examples.length > 4 ||
    !value.examples.every(
      (example) => typeof example === "string" && example.length <= 120,
    )
  ) {
    return null;
  }

  const commonValues: ColumnProfile["commonValues"] = [];
  for (const commonValue of value.commonValues) {
    if (
      !isRecord(commonValue) ||
      typeof commonValue.value !== "string" ||
      commonValue.value.length > 120 ||
      !isIntegerBetween(commonValue.count, 1, totalRows)
    ) {
      return null;
    }
    commonValues.push({
      value: commonValue.value,
      count: commonValue.count,
    });
  }

  let numericSummary: NumericSummary | undefined;
  if (value.numericSummary !== undefined) {
    if (
      !isRecord(value.numericSummary) ||
      !isFiniteNumber(value.numericSummary.min) ||
      !isFiniteNumber(value.numericSummary.max) ||
      !isFiniteNumber(value.numericSummary.average) ||
      value.numericSummary.min > value.numericSummary.max
    ) {
      return null;
    }
    numericSummary = {
      min: value.numericSummary.min,
      max: value.numericSummary.max,
      average: value.numericSummary.average,
    };
  }

  return {
    column: expectedColumn,
    populatedRows: value.populatedRows,
    distinctValues: value.distinctValues,
    commonValues,
    examples: value.examples,
    ...(numericSummary ? { numericSummary } : {}),
  };
}

export function parseChatContext(
  value: unknown,
): ValidationResult<ChatContext> {
  if (!isRecord(value)) {
    return { valid: false, reason: "context-not-object" };
  }
  if (
    !isIntegerBetween(value.totalRows, 0, Number.MAX_SAFE_INTEGER) ||
    !isIntegerBetween(value.totalColumns, 1, Number.MAX_SAFE_INTEGER) ||
    !Array.isArray(value.columns) ||
    value.columns.length === 0 ||
    value.columns.length > MAX_CONTEXT_COLUMNS ||
    value.totalColumns < value.columns.length ||
    !value.columns.every(
      (column) => typeof column === "string" && column.length <= 120,
    ) ||
    !Array.isArray(value.columnProfiles) ||
    value.columnProfiles.length !== value.columns.length ||
    !Array.isArray(value.evidenceRows) ||
    value.evidenceRows.length > MAX_CONTEXT_ROWS
  ) {
    return { valid: false, reason: "context-shape-invalid" };
  }

  const columns = value.columns;
  const columnProfiles: ColumnProfile[] = [];
  for (const [index, profile] of value.columnProfiles.entries()) {
    const parsedProfile = parseColumnProfile(
      profile,
      columns[index],
      value.totalRows,
    );
    if (!parsedProfile) {
      return { valid: false, reason: "context-column-profile-invalid" };
    }
    columnProfiles.push(parsedProfile);
  }

  const evidenceRows: ChatContext["evidenceRows"] = [];
  for (const row of value.evidenceRows) {
    if (
      !isRecord(row) ||
      !isIntegerBetween(row.csvRow, 2, value.totalRows + 1) ||
      !isRecord(row.values) ||
      !Object.entries(row.values).every(
        ([column, cell]) =>
          columns.includes(column) &&
          typeof cell === "string" &&
          cell.length <= MAX_CONTEXT_CELL_LENGTH,
      )
    ) {
      return { valid: false, reason: "context-evidence-row-invalid" };
    }

    evidenceRows.push({
      csvRow: row.csvRow,
      values: Object.fromEntries(
        Object.entries(row.values).map(([column, cell]) => [
          column,
          cell as string,
        ]),
      ),
    });
  }

  return {
    valid: true,
    value: {
      totalRows: value.totalRows,
      totalColumns: value.totalColumns,
      columns,
      columnProfiles,
      evidenceRows,
    },
  };
}

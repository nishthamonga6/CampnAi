export type CsvRow = Record<string, string>;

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

type EvidenceRow = {
  csvRow: number;
  values: CsvRow;
};

export type CsvContext = {
  totalRows: number;
  totalColumns: number;
  columns: string[];
  columnProfiles: ColumnProfile[];
  evidenceRows: EvidenceRow[];
};

const MAX_COLUMNS = 30;
const MAX_EVIDENCE_ROWS = 20;
const MAX_CELL_LENGTH = 180;
const MAX_DISTINCT_VALUES_TO_TRACK = 5000;

export function buildCsvContext(
  headers: string[],
  rows: CsvRow[],
  question: string,
): CsvContext {
  const columns = headers.slice(0, MAX_COLUMNS);

  return {
    totalRows: rows.length,
    totalColumns: headers.length,
    columns,
    columnProfiles: columns.map((column) => profileColumn(column, rows)),
    evidenceRows: selectEvidenceRows(columns, rows, question),
  };
}

function profileColumn(column: string, rows: CsvRow[]): ColumnProfile {
  const frequencies = new Map<string, number>();
  const examples: string[] = [];
  let populatedRows = 0;
  let numericCount = 0;
  let numericAverage = 0;
  let numericMin = Number.POSITIVE_INFINITY;
  let numericMax = Number.NEGATIVE_INFINITY;
  let distinctValuesTruncated = false;

  for (const row of rows) {
    const value = (row[column] ?? "").trim();
    if (!value) {
      continue;
    }

    populatedRows++;
    const count = frequencies.get(value);
    if (count !== undefined) {
      frequencies.set(value, count + 1);
    } else if (frequencies.size < MAX_DISTINCT_VALUES_TO_TRACK) {
      frequencies.set(value, 1);
      if (examples.length < 4) {
        examples.push(value.slice(0, 120));
      }
    } else {
      distinctValuesTruncated = true;
    }

    const numericValue = parseNumericValue(value);
    if (numericValue !== null) {
      numericCount++;
      numericAverage =
        numericAverage * ((numericCount - 1) / numericCount) +
        numericValue / numericCount;
      numericMin = Math.min(numericMin, numericValue);
      numericMax = Math.max(numericMax, numericValue);
    }
  }

  const isMostlyNumeric =
    populatedRows > 0 && numericCount / populatedRows >= 0.7;
  const commonValues =
    !distinctValuesTruncated && frequencies.size <= 100
      ? [...frequencies.entries()]
          .sort((left, right) => right[1] - left[1])
          .slice(0, 6)
          .map(([value, count]) => ({ value: value.slice(0, 120), count }))
      : [];

  return {
    column,
    populatedRows,
    distinctValues: frequencies.size,
    commonValues,
    examples,
    ...(isMostlyNumeric
      ? {
          numericSummary: {
            min: numericMin,
            max: numericMax,
            average: Number(numericAverage.toFixed(2)),
          },
        }
      : {}),
  };
}

function parseNumericValue(value: string) {
  const normalized = value.replace(/[₹$€£,\s%]/g, "");
  if (!/^[-+]?(?:\d+\.?\d*|\.\d+)$/.test(normalized)) {
    return null;
  }

  const number = Number(normalized);
  return Number.isFinite(number) ? number : null;
}

function selectEvidenceRows(
  columns: string[],
  rows: CsvRow[],
  question: string,
): EvidenceRow[] {
  const ignoredTerms = new Set([
    "and",
    "are",
    "can",
    "for",
    "from",
    "have",
    "help",
    "how",
    "into",
    "more",
    "please",
    "show",
    "that",
    "the",
    "this",
    "what",
    "which",
    "with",
  ]);
  const terms = [...new Set(question.toLocaleLowerCase().match(/[a-z0-9]{3,}/g) ?? [])]
    .filter((term) => !ignoredTerms.has(term))
    .slice(0, 12);
  const matches: Array<{ index: number; score: number }> = [];

  if (terms.length > 0) {
    rows.forEach((row, index) => {
      let score = 0;
      for (const column of columns) {
        const value = (row[column] ?? "").toLocaleLowerCase();
        if (!value) {
          continue;
        }
        for (const term of terms) {
          if (value.includes(term)) {
            score++;
          }
        }
      }
      if (score > 0) {
        matches.push({ index, score });
      }
    });
  }

  matches.sort((left, right) => right.score - left.score || left.index - right.index);
  const selected = new Set(matches.slice(0, MAX_EVIDENCE_ROWS).map(({ index }) => index));

  if (selected.size < MAX_EVIDENCE_ROWS && rows.length > 0) {
    const sampleCount = Math.min(MAX_EVIDENCE_ROWS, rows.length);
    for (let sample = 0; sample < sampleCount && selected.size < MAX_EVIDENCE_ROWS; sample++) {
      const index =
        sampleCount === 1
          ? 0
          : Math.floor((sample * (rows.length - 1)) / (sampleCount - 1));
      selected.add(index);
    }
  }

  return [...selected]
    .sort((left, right) => left - right)
    .map((index) => ({
      csvRow: index + 2,
      values: Object.fromEntries(
        columns.map((column) => [
          column,
          (rows[index][column] ?? "").slice(0, MAX_CELL_LENGTH),
        ]),
      ),
    }));
}

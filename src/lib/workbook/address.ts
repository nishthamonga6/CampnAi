// A1-notation helpers. Rows and columns are 0-based internally.

export type CellRef = { row: number; col: number };
export type RangeRef = { r1: number; c1: number; r2: number; c2: number };

export function colToLetters(col: number): string {
  let n = col + 1;
  let letters = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

export function lettersToCol(letters: string): number {
  const upper = letters.toUpperCase();
  if (!/^[A-Z]{1,3}$/.test(upper)) {
    return -1;
  }
  let n = 0;
  for (const ch of upper) {
    n = n * 26 + (ch.charCodeAt(0) - 64);
  }
  return n - 1;
}

export function toA1(row: number, col: number): string {
  return `${colToLetters(col)}${row + 1}`;
}

export function parseA1(address: string): CellRef | null {
  const match = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(address.trim());
  if (!match) {
    return null;
  }
  const col = lettersToCol(match[1]);
  const row = Number(match[2]) - 1;
  if (col < 0 || row < 0) {
    return null;
  }
  return { row, col };
}

/**
 * Parses "A1:C5", "B3", "A:C" (whole columns), or "2:5" (whole rows).
 * Whole columns/rows are clamped to the given sheet size.
 */
export function parseRange(
  range: string,
  bounds?: { rowCount: number; colCount: number },
): RangeRef | null {
  const text = range.trim().replace(/\$/g, "");
  const maxRow = (bounds?.rowCount ?? 1) - 1;
  const maxCol = (bounds?.colCount ?? 1) - 1;

  const colsOnly = /^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/.exec(text);
  if (colsOnly) {
    const c1 = lettersToCol(colsOnly[1]);
    const c2 = lettersToCol(colsOnly[2]);
    if (c1 < 0 || c2 < 0) return null;
    return normalizeRange({ r1: 0, c1, r2: Math.max(0, maxRow), c2 });
  }
  const rowsOnly = /^(\d{1,7}):(\d{1,7})$/.exec(text);
  if (rowsOnly) {
    const r1 = Number(rowsOnly[1]) - 1;
    const r2 = Number(rowsOnly[2]) - 1;
    if (r1 < 0 || r2 < 0) return null;
    return normalizeRange({ r1, c1: 0, r2, c2: Math.max(0, maxCol) });
  }

  const [startText, endText] = text.split(":");
  const start = parseA1(startText ?? "");
  if (!start) return null;
  if (endText === undefined) {
    return { r1: start.row, c1: start.col, r2: start.row, c2: start.col };
  }
  const end = parseA1(endText);
  if (!end) return null;
  return normalizeRange({ r1: start.row, c1: start.col, r2: end.row, c2: end.col });
}

export function normalizeRange(range: RangeRef): RangeRef {
  return {
    r1: Math.min(range.r1, range.r2),
    c1: Math.min(range.c1, range.c2),
    r2: Math.max(range.r1, range.r2),
    c2: Math.max(range.c1, range.c2),
  };
}

export function rangeToA1(range: RangeRef): string {
  const start = toA1(range.r1, range.c1);
  const end = toA1(range.r2, range.c2);
  return start === end ? start : `${start}:${end}`;
}

export function rangeContains(range: RangeRef, row: number, col: number): boolean {
  return row >= range.r1 && row <= range.r2 && col >= range.c1 && col <= range.c2;
}

export function rangesOverlap(a: RangeRef, b: RangeRef): boolean {
  return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
}

export function rangeSize(range: RangeRef): number {
  return (range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1);
}

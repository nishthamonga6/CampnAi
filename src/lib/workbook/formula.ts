// Spreadsheet formula engine: tokenizer, parser, evaluator, and formula
// rewriting (fill/copy translation, row/column insert/delete, sheet rename).
// Pure TypeScript with no dependencies so it runs in the browser, on the
// server, and under `node --test`.

import type { CellValue, Sheet, Workbook } from "./types.ts";
import { colToLetters, lettersToCol, parseA1 } from "./address.ts";

// ---------------------------------------------------------------------------
// Values
// ---------------------------------------------------------------------------

export type FormulaErrorCode =
  | "#DIV/0!"
  | "#VALUE!"
  | "#REF!"
  | "#NAME?"
  | "#N/A"
  | "#NUM!"
  | "#CIRC!";

export type FormulaError = { error: FormulaErrorCode };

export type FormulaValue = number | string | boolean | null | FormulaError;

const ERROR_CODES: FormulaErrorCode[] = [
  "#DIV/0!",
  "#VALUE!",
  "#REF!",
  "#NAME?",
  "#N/A",
  "#NUM!",
  "#CIRC!",
];

const ERRORS = Object.fromEntries(
  ERROR_CODES.map((code) => [code, Object.freeze({ error: code })]),
) as Record<FormulaErrorCode, FormulaError>;

const DIV0 = ERRORS["#DIV/0!"];
const VALUE = ERRORS["#VALUE!"];
const REF = ERRORS["#REF!"];
const NAME = ERRORS["#NAME?"];
const NA = ERRORS["#N/A"];
const NUM = ERRORS["#NUM!"];
const CIRC = ERRORS["#CIRC!"];

export function isFormulaError(value: unknown): value is FormulaError {
  return (
    typeof value === "object" &&
    value !== null &&
    "error" in value &&
    typeof (value as { error: unknown }).error === "string"
  );
}

type RangeVal = {
  t: "range";
  sheet: Sheet;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
};

type Val = FormulaValue | RangeVal;

function isRange(value: Val): value is RangeVal {
  return typeof value === "object" && value !== null && "t" in value;
}

// ---------------------------------------------------------------------------
// Dates (Excel 1900 system, including the 1900 leap-year bug)
// ---------------------------------------------------------------------------

const DAY_MS = 86_400_000;
const EPOCH = Date.UTC(1899, 11, 30);

export function dateToSerial(year: number, month: number, day: number): number {
  const serial = Math.round((Date.UTC(year, month - 1, day) - EPOCH) / DAY_MS);
  return serial < 61 ? serial - 1 : serial;
}

export function serialToDate(serial: number): { year: number; month: number; day: number } {
  const whole = Math.floor(serial);
  if (whole === 60) {
    return { year: 1900, month: 2, day: 29 };
  }
  const date = new Date(EPOCH + (whole < 60 ? whole + 1 : whole) * DAY_MS);
  return {
    year: date.getUTCFullYear(),
    month: date.getUTCMonth() + 1,
    day: date.getUTCDate(),
  };
}

const MONTHS = [
  "january",
  "february",
  "march",
  "april",
  "may",
  "june",
  "july",
  "august",
  "september",
  "october",
  "november",
  "december",
];
const DAYS = ["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"];

function monthFromName(name: string): number {
  const lower = name.toLowerCase();
  if (lower.length < 3) return -1;
  const index = MONTHS.findIndex((month) => month.startsWith(lower));
  return index < 0 ? -1 : index + 1;
}

function validDate(year: number, month: number, day: number): boolean {
  if (month < 1 || month > 12 || day < 1) return false;
  const last = new Date(Date.UTC(year, month, 0)).getUTCDate();
  return day <= last;
}

function parseDateText(text: string): number | null {
  let match = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(text);
  if (match) {
    const [y, m, d] = [Number(match[1]), Number(match[2]), Number(match[3])];
    return validDate(y, m, d) ? dateToSerial(y, m, d) : null;
  }
  match = /^(\d{1,2})[-\s]([A-Za-z]{3,9})[-\s,]+(\d{4})$/.exec(text);
  if (match) {
    const m = monthFromName(match[2]);
    const [y, d] = [Number(match[3]), Number(match[1])];
    return m > 0 && validDate(y, m, d) ? dateToSerial(y, m, d) : null;
  }
  match = /^([A-Za-z]{3,9})\.?\s+(\d{1,2}),?\s+(\d{4})$/.exec(text);
  if (match) {
    const m = monthFromName(match[1]);
    const [y, d] = [Number(match[3]), Number(match[2])];
    return m > 0 && validDate(y, m, d) ? dateToSerial(y, m, d) : null;
  }
  return null;
}

function todaySerial(): number {
  const now = new Date();
  return dateToSerial(now.getFullYear(), now.getMonth() + 1, now.getDate());
}

// ---------------------------------------------------------------------------
// Coercion
// ---------------------------------------------------------------------------

/** Parses numeric-looking text ("1,200", "$5", "12%", "2026-01-31"); null if not numeric. */
export function parseNumericText(text: string): number | null {
  const trimmed = text.trim();
  if (!trimmed) return null;
  const match = /^([+-]?)\$?((?:\d{1,3}(?:,\d{3})+|\d*)(?:\.\d*)?(?:[eE][+-]?\d+)?)(%?)$/.exec(trimmed);
  if (match && /\d/.test(match[2])) {
    const value = Number(match[2].replace(/,/g, ""));
    if (Number.isFinite(value)) {
      const signed = match[1] === "-" ? -value : value;
      return match[3] ? signed / 100 : signed;
    }
  }
  return parseDateText(trimmed);
}

function toNumber(value: FormulaValue): number | FormulaError {
  if (value === null) return 0;
  if (typeof value === "number") return value;
  if (typeof value === "boolean") return value ? 1 : 0;
  if (typeof value === "string") {
    const parsed = parseNumericText(value);
    return parsed === null ? VALUE : parsed;
  }
  return value;
}

function generalNumber(value: number): string {
  if (Object.is(value, -0) || value === 0) return "0";
  if (Number.isInteger(value) && Math.abs(value) < 1e15) return String(value);
  return String(Number(value.toPrecision(15)));
}

function toText(value: FormulaValue): string | FormulaError {
  if (value === null) return "";
  if (typeof value === "string") return value;
  if (typeof value === "number") return generalNumber(value);
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return value;
}

function toBool(value: FormulaValue): boolean | FormulaError {
  if (value === null) return false;
  if (typeof value === "boolean") return value;
  if (typeof value === "number") return value !== 0;
  if (typeof value === "string") {
    const upper = value.trim().toUpperCase();
    if (upper === "TRUE") return true;
    if (upper === "FALSE") return false;
    return VALUE;
  }
  return value;
}

export function formatFormulaValue(value: FormulaValue): string {
  if (value === null) return "";
  if (isFormulaError(value)) return value.error;
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") return generalNumber(value);
  return value;
}

function typeRank(value: number | string | boolean): number {
  return typeof value === "number" ? 0 : typeof value === "string" ? 1 : 2;
}

/** Excel ordering: numbers < text < booleans; text is case-insensitive. */
function compareValues(
  left: number | string | boolean | null,
  right: number | string | boolean | null,
): number {
  if (left === null && right === null) return 0;
  const a = left === null ? blankLike(right) : left;
  const b = right === null ? blankLike(left) : right;
  if (a === null || b === null) return 0;
  const rankA = typeRank(a);
  const rankB = typeRank(b);
  if (rankA !== rankB) return rankA < rankB ? -1 : 1;
  if (typeof a === "string" && typeof b === "string") {
    const x = a.toLowerCase();
    const y = b.toLowerCase();
    return x < y ? -1 : x > y ? 1 : 0;
  }
  const x = Number(a);
  const y = Number(b);
  return x < y ? -1 : x > y ? 1 : 0;
}

function blankLike(other: number | string | boolean | null): number | string | boolean | null {
  if (typeof other === "number") return 0;
  if (typeof other === "string") return "";
  if (typeof other === "boolean") return false;
  return null;
}

function wildcardRegex(pattern: string, anchored: boolean): RegExp {
  let source = "";
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i];
    if (ch === "~" && i + 1 < pattern.length && "*?~".includes(pattern[i + 1])) {
      source += escapeRegex(pattern[++i]);
    } else if (ch === "*") {
      source += "[\\s\\S]*";
    } else if (ch === "?") {
      source += "[\\s\\S]";
    } else {
      source += escapeRegex(ch);
    }
  }
  return new RegExp(anchored ? `^${source}$` : source, "i");
}

function escapeRegex(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

// ---------------------------------------------------------------------------
// Number formatting (TEXT() and display)
// ---------------------------------------------------------------------------

type FormatSegment = { lit: string } | { pat: string };

function splitSections(format: string): string[] {
  const sections: string[] = [];
  let current = "";
  let inQuote = false;
  for (let i = 0; i < format.length; i++) {
    const ch = format[i];
    if (ch === '"') inQuote = !inQuote;
    if (ch === "\\" && !inQuote && i + 1 < format.length) {
      current += ch + format[++i];
      continue;
    }
    if (ch === ";" && !inQuote) {
      sections.push(current);
      current = "";
    } else {
      current += ch;
    }
  }
  sections.push(current);
  return sections;
}

function cleanBrackets(section: string): string {
  return section
    .replace(/\[\$([^\]-]*)[^\]]*\]/g, (_, symbol: string) => (symbol ? `"${symbol}"` : ""))
    .replace(/\[[^\]]*\]/g, "");
}

function segmentize(section: string): FormatSegment[] {
  const segments: FormatSegment[] = [];
  for (let i = 0; i < section.length; i++) {
    const ch = section[i];
    if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      const text = end < 0 ? section.slice(i + 1) : section.slice(i + 1, end);
      segments.push({ lit: text });
      i = end < 0 ? section.length : end;
    } else if (ch === "\\" && i + 1 < section.length) {
      segments.push({ lit: section[++i] });
    } else if (ch === "_" && i + 1 < section.length) {
      segments.push({ lit: " " });
      i++;
    } else if (ch === "*") {
      i++;
    } else if ("0#?,.".includes(ch)) {
      segments.push({ pat: ch });
    } else {
      segments.push({ lit: ch });
    }
  }
  return segments;
}

function isDateFormat(section: string): boolean {
  const stripped = section.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  if (/[0#?]/.test(stripped)) return false;
  return /[ydhs]/i.test(stripped) || /m/i.test(stripped);
}

function formatDateValue(serial: number, format: string): string {
  const { year, month, day } = serialToDate(serial);
  const fraction = serial - Math.floor(serial);
  let seconds = Math.round(fraction * 86_400);
  if (seconds >= 86_400) seconds = 86_399;
  const hours = Math.floor(seconds / 3600);
  const minutes = Math.floor((seconds % 3600) / 60);
  const secs = seconds % 60;
  const twelveHour = /am\/pm|a\/p/i.test(format);
  const weekday = new Date(Date.UTC(year, month - 1, day)).getUTCDay();

  const tokens =
    format.match(/"[^"]*"|\\.|yyyy|yy|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|am\/pm|a\/p|./gi) ?? [];
  let out = "";
  let lastWasHour = false;
  for (let index = 0; index < tokens.length; index++) {
    const token = tokens[index];
    const lower = token.toLowerCase();
    const nextIsSeconds = tokens.slice(index + 1).find((t) => /^[a-z]/i.test(t))?.toLowerCase().startsWith("s");
    if (token.startsWith('"')) {
      out += token.slice(1, -1);
    } else if (token.startsWith("\\")) {
      out += token.slice(1);
    } else if (lower === "yyyy") {
      out += String(year).padStart(4, "0");
    } else if (lower === "yy") {
      out += String(year % 100).padStart(2, "0");
    } else if (lower === "mmmmm") {
      out += MONTHS[month - 1][0].toUpperCase();
    } else if (lower === "mmmm") {
      out += capitalize(MONTHS[month - 1]);
    } else if (lower === "mmm") {
      out += capitalize(MONTHS[month - 1].slice(0, 3));
    } else if (lower === "mm" || lower === "m") {
      const asMinutes = lastWasHour || nextIsSeconds;
      const n = asMinutes ? minutes : month;
      out += lower === "mm" ? String(n).padStart(2, "0") : String(n);
    } else if (lower === "dddd") {
      out += capitalize(DAYS[weekday]);
    } else if (lower === "ddd") {
      out += capitalize(DAYS[weekday].slice(0, 3));
    } else if (lower === "dd") {
      out += String(day).padStart(2, "0");
    } else if (lower === "d") {
      out += String(day);
    } else if (lower === "hh" || lower === "h") {
      let h = hours;
      if (twelveHour) h = h % 12 === 0 ? 12 : h % 12;
      out += lower === "hh" ? String(h).padStart(2, "0") : String(h);
    } else if (lower === "ss" || lower === "s") {
      out += lower === "ss" ? String(secs).padStart(2, "0") : String(secs);
    } else if (lower === "am/pm") {
      out += hours < 12 ? "AM" : "PM";
    } else if (lower === "a/p") {
      out += hours < 12 ? "A" : "P";
    } else {
      out += token;
    }
    if (/^[a-z]/i.test(token)) {
      lastWasHour = lower === "h" || lower === "hh";
    }
  }
  return out;
}

function capitalize(text: string): string {
  return text.charAt(0).toUpperCase() + text.slice(1);
}

function roundHalfAway(value: number, digits: number): number {
  if (digits < 0) {
    const factor = 10 ** -digits;
    return Math.sign(value) * Math.round(Math.abs(value) / factor) * factor;
  }
  const factor = 10 ** digits;
  return (Math.sign(value) * Math.round(Number((Math.abs(value) * factor).toPrecision(15)))) / factor;
}

function addThousands(digits: string): string {
  return digits.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
}

function formatNumberSection(value: number, segments: FormatSegment[], negativeSign: boolean): string {
  const patIndexes = segments.flatMap((segment, index) => ("pat" in segment ? [index] : []));
  const literalText = (list: FormatSegment[]) =>
    list.map((segment) => ("lit" in segment ? segment.lit : segment.pat)).join("");
  if (patIndexes.length === 0) {
    return (negativeSign ? "-" : "") + literalText(segments);
  }
  const percentCount = segments.filter((segment) => "lit" in segment && segment.lit === "%").length;
  let n = Math.abs(value) * 100 ** percentCount;
  const first = patIndexes[0];
  const last = patIndexes[patIndexes.length - 1];
  const prefix = literalText(segments.slice(0, first));
  const suffix = literalText(segments.slice(last + 1));
  const middle = segments.slice(first, last + 1);
  const sign = negativeSign ? "-" : "";

  const interleaved = middle.some((segment) => "lit" in segment);
  if (interleaved && !middle.some((segment) => "pat" in segment && segment.pat === ".")) {
    // Mask mode, e.g. "(000) 000-0000": fill digit placeholders right to left.
    let digits = String(Math.round(n));
    let out = "";
    let firstPlaceholder = -1;
    for (let i = middle.length - 1; i >= 0; i--) {
      const segment = middle[i];
      if ("lit" in segment) {
        out = segment.lit + out;
      } else if (segment.pat === ",") {
        continue;
      } else {
        firstPlaceholder = i;
        if (digits.length) {
          out = digits[digits.length - 1] + out;
          digits = digits.slice(0, -1);
        } else if (segment.pat === "0") {
          out = "0" + out;
        } else if (segment.pat === "?") {
          out = " " + out;
        }
      }
    }
    if (digits.length && firstPlaceholder >= 0) out = digits + out;
    return sign + prefix + out + suffix;
  }

  const pattern = middle.map((segment) => ("pat" in segment ? segment.pat : "")).join("");
  const dot = pattern.indexOf(".");
  let intPattern = dot < 0 ? pattern : pattern.slice(0, dot);
  const decPattern = dot < 0 ? "" : pattern.slice(dot + 1).replace(/,/g, "");
  const trailingCommas = /,+$/.exec(intPattern)?.[0].length ?? 0;
  if (trailingCommas) {
    n /= 1000 ** trailingCommas;
    intPattern = intPattern.slice(0, -trailingCommas);
  }
  const thousands = intPattern.includes(",");
  const decimals = (decPattern.match(/[0#?]/g) ?? []).length;
  const minDecimals = (decPattern.match(/0/g) ?? []).length;
  const minInt = (intPattern.match(/0/g) ?? []).length;

  const fixed = roundHalfAway(n, decimals).toFixed(decimals);
  let [intDigits, decDigits = ""] = fixed.split(".");
  while (decDigits.length > minDecimals && decDigits.endsWith("0")) {
    decDigits = decDigits.slice(0, -1);
  }
  if (intDigits === "0" && minInt === 0) intDigits = "";
  intDigits = intDigits.padStart(minInt, "0");
  if (thousands) intDigits = addThousands(intDigits);
  const body = decDigits.length || dot >= 0 && minDecimals > 0 ? `${intDigits}.${decDigits}` : intDigits;
  const isZero = Number(fixed) === 0;
  return (isZero ? "" : sign) + prefix + (body || "0") + suffix;
}

/** Formats a number with an Excel number format code ("$#,##0.00", "0.0%", "dd-mmm-yyyy", ...). */
export function formatNumber(value: number, numFmt: string): string {
  if (!Number.isFinite(value)) return "#NUM!";
  const format = numFmt.trim();
  if (!format || /^general$/i.test(format) || format === "@") return generalNumber(value);
  const sections = splitSections(format).map(cleanBrackets);
  let section = sections[0];
  let negativeSign = value < 0;
  if (value < 0 && sections.length > 1 && sections[1] !== "") {
    section = sections[1];
    negativeSign = false;
  } else if (value === 0 && sections.length > 2 && sections[2] !== "") {
    section = sections[2];
  }
  if (/^general$/i.test(section.trim())) return (negativeSign ? "-" : "") + generalNumber(Math.abs(value));
  if (isDateFormat(section)) {
    if (value < 0) return "#NUM!";
    return formatDateValue(value, section);
  }
  const sci = /([0#.]+)E([+-])(0+)/i.exec(section);
  if (sci) {
    const decimals = (sci[1].split(".")[1] ?? "").length;
    const [mantissa, exponent] = Math.abs(value).toExponential(decimals).split("e");
    const expNumber = Number(exponent);
    const expText =
      (expNumber < 0 ? "-" : sci[2] === "+" ? "+" : "") +
      String(Math.abs(expNumber)).padStart(sci[3].length, "0");
    return (negativeSign ? "-" : "") + `${mantissa}E${expText}`;
  }
  return formatNumberSection(value, segmentize(section), negativeSign);
}

// ---------------------------------------------------------------------------
// Tokenizer
// ---------------------------------------------------------------------------

type RefPart = { row?: number; col?: number; rowAbs: boolean; colAbs: boolean };

type RefToken = {
  kind: "cell" | "range" | "cols" | "rows";
  sheet: string | null;
  start: RefPart;
  end: RefPart;
};

type TokenBody =
  | { t: "num"; v: number }
  | { t: "str"; v: string }
  | { t: "bool"; v: boolean }
  | { t: "err"; v: FormulaErrorCode }
  | { t: "ref"; ref: RefToken }
  | { t: "func"; name: string }
  | { t: "name"; name: string }
  | { t: "op"; v: string }
  | { t: "lp" }
  | { t: "rp" }
  | { t: "comma" };

type Token = TokenBody & { start: number; end: number };

class FormulaSyntaxError extends Error {
  code: FormulaErrorCode;
  constructor(message: string, code: FormulaErrorCode = "#VALUE!") {
    super(message);
    this.code = code;
  }
}

const REF_RE =
  /(?:('(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)(?![A-Za-z0-9_(.!])/y;
const NUM_RE = /(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/y;
const IDENT_RE = /[A-Za-z_][A-Za-z0-9_.]*/y;
const ERR_RE = /#(?:DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|CIRC!)/y;

function parseRefPart(text: string): RefPart | null {
  let match = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(text);
  if (match) {
    const row = Number(match[4]) - 1;
    const col = lettersToCol(match[2]);
    if (row < 0 || col < 0) return null;
    return { col, row, colAbs: match[1] === "$", rowAbs: match[3] === "$" };
  }
  match = /^(\$?)([A-Za-z]{1,3})$/.exec(text);
  if (match) {
    const col = lettersToCol(match[2]);
    return col < 0 ? null : { col, colAbs: match[1] === "$", rowAbs: false };
  }
  match = /^(\$?)(\d+)$/.exec(text);
  if (match) {
    const row = Number(match[2]) - 1;
    return row < 0 ? null : { row, rowAbs: match[1] === "$", colAbs: false };
  }
  return null;
}

function parseRefText(sheetRaw: string | undefined, text: string): RefToken | null {
  const sheet = sheetRaw
    ? sheetRaw.startsWith("'")
      ? sheetRaw.slice(1, -1).replace(/''/g, "'")
      : sheetRaw
    : null;
  const [startText, endText] = text.split(":");
  const start = parseRefPart(startText);
  if (!start) return null;
  if (endText === undefined) {
    if (start.row === undefined || start.col === undefined) return null;
    return { kind: "cell", sheet, start, end: start };
  }
  const end = parseRefPart(endText);
  if (!end) return null;
  const startIsCell = start.row !== undefined && start.col !== undefined;
  const endIsCell = end.row !== undefined && end.col !== undefined;
  if (startIsCell && endIsCell) return { kind: "range", sheet, start, end };
  if (start.row === undefined && end.row === undefined) return { kind: "cols", sheet, start, end };
  if (start.col === undefined && end.col === undefined) return { kind: "rows", sheet, start, end };
  return null;
}

function tokenize(source: string): Token[] {
  const tokens: Token[] = [];
  let pos = 0;
  const at = (re: RegExp) => {
    re.lastIndex = pos;
    return re.exec(source);
  };
  while (pos < source.length) {
    const ch = source[pos];
    if (/\s/.test(ch)) {
      pos++;
      continue;
    }
    const start = pos;
    if (ch === '"') {
      let value = "";
      pos++;
      let closed = false;
      while (pos < source.length) {
        if (source[pos] === '"') {
          if (source[pos + 1] === '"') {
            value += '"';
            pos += 2;
            continue;
          }
          pos++;
          closed = true;
          break;
        }
        value += source[pos++];
      }
      if (!closed) throw new FormulaSyntaxError("A text value is missing its closing quote.");
      tokens.push({ t: "str", v: value, start, end: pos });
      continue;
    }
    if (ch === "#") {
      const match = at(ERR_RE);
      if (!match) throw new FormulaSyntaxError(`Unexpected "#" at position ${pos + 1}.`);
      pos += match[0].length;
      tokens.push({ t: "err", v: match[0] as FormulaErrorCode, start, end: pos });
      continue;
    }
    const refMatch = at(REF_RE);
    if (refMatch) {
      const ref = parseRefText(refMatch[1], refMatch[2]);
      if (ref) {
        pos += refMatch[0].length;
        tokens.push({ t: "ref", ref, start, end: pos });
        continue;
      }
    }
    const numMatch = at(NUM_RE);
    if (numMatch) {
      pos += numMatch[0].length;
      tokens.push({ t: "num", v: Number(numMatch[0]), start, end: pos });
      continue;
    }
    const identMatch = at(IDENT_RE);
    if (identMatch) {
      pos += identMatch[0].length;
      const name = identMatch[0];
      let look = pos;
      while (look < source.length && /\s/.test(source[look])) look++;
      if (source[look] === "(") {
        tokens.push({ t: "func", name: name.toUpperCase(), start, end: pos });
      } else if (/^(TRUE|FALSE)$/i.test(name)) {
        tokens.push({ t: "bool", v: name.toUpperCase() === "TRUE", start, end: pos });
      } else {
        tokens.push({ t: "name", name, start, end: pos });
      }
      continue;
    }
    const two = source.slice(pos, pos + 2);
    if (two === "<>" || two === "<=" || two === ">=") {
      pos += 2;
      tokens.push({ t: "op", v: two, start, end: pos });
      continue;
    }
    if ("+-*/^&=<>%".includes(ch)) {
      pos++;
      tokens.push({ t: "op", v: ch, start, end: pos });
      continue;
    }
    if (ch === "(") {
      pos++;
      tokens.push({ t: "lp", start, end: pos });
      continue;
    }
    if (ch === ")") {
      pos++;
      tokens.push({ t: "rp", start, end: pos });
      continue;
    }
    if (ch === "," || ch === ";") {
      pos++;
      tokens.push({ t: "comma", start, end: pos });
      continue;
    }
    throw new FormulaSyntaxError(`Unexpected character "${ch}" at position ${pos + 1}.`);
  }
  return tokens;
}

// ---------------------------------------------------------------------------
// Parser
// ---------------------------------------------------------------------------

type Node =
  | { k: "num"; v: number }
  | { k: "str"; v: string }
  | { k: "bool"; v: boolean }
  | { k: "err"; v: FormulaErrorCode }
  | { k: "ref"; ref: RefToken }
  | { k: "name"; name: string }
  | { k: "empty" }
  | { k: "func"; name: string; args: Node[] }
  | { k: "un"; op: string; a: Node }
  | { k: "bin"; op: string; l: Node; r: Node }
  | { k: "pct"; a: Node };

function parseTokens(tokens: Token[]): Node {
  let index = 0;
  const peek = () => tokens[index];
  const isOp = (values: string[]) => {
    const token = peek();
    return token !== undefined && token.t === "op" && values.includes(token.v);
  };

  function binary(next: () => Node, ops: string[]): Node {
    let left = next();
    while (isOp(ops)) {
      const op = (tokens[index++] as { v: string }).v;
      left = { k: "bin", op, l: left, r: next() };
    }
    return left;
  }

  const comparison = (): Node => binary(concat, ["=", "<>", "<", ">", "<=", ">="]);
  const concat = (): Node => binary(additive, ["&"]);
  const additive = (): Node => binary(multiplicative, ["+", "-"]);
  const multiplicative = (): Node => binary(power, ["*", "/"]);
  const power = (): Node => binary(unary, ["^"]);

  function unary(): Node {
    if (isOp(["+", "-"])) {
      const op = (tokens[index++] as { v: string }).v;
      return { k: "un", op, a: unary() };
    }
    let node = primary();
    while (isOp(["%"])) {
      index++;
      node = { k: "pct", a: node };
    }
    return node;
  }

  function primary(): Node {
    const token = tokens[index++];
    if (!token) throw new FormulaSyntaxError("The formula ends unexpectedly.");
    switch (token.t) {
      case "num":
        return { k: "num", v: token.v };
      case "str":
        return { k: "str", v: token.v };
      case "bool":
        return { k: "bool", v: token.v };
      case "err":
        return { k: "err", v: token.v };
      case "ref":
        return { k: "ref", ref: token.ref };
      case "name":
        return { k: "name", name: token.name };
      case "lp": {
        const inner = comparison();
        if (peek()?.t !== "rp") throw new FormulaSyntaxError("A closing parenthesis is missing.");
        index++;
        return inner;
      }
      case "func": {
        index++; // "("
        const args: Node[] = [];
        if (peek()?.t === "rp") {
          index++;
          return { k: "func", name: token.name, args };
        }
        for (;;) {
          const next = peek();
          if (next?.t === "comma" || next?.t === "rp") {
            args.push({ k: "empty" });
          } else {
            args.push(comparison());
          }
          const after = tokens[index++];
          if (!after) throw new FormulaSyntaxError(`${token.name}( is missing a closing parenthesis.`);
          if (after.t === "rp") break;
          if (after.t !== "comma") throw new FormulaSyntaxError(`Unexpected item in ${token.name}( arguments.`);
        }
        return { k: "func", name: token.name, args };
      }
      default:
        throw new FormulaSyntaxError(`Unexpected "${tokenText(token)}" in the formula.`);
    }
  }

  const node = comparison();
  if (index < tokens.length) {
    throw new FormulaSyntaxError(`Unexpected "${tokenText(tokens[index])}" in the formula.`);
  }
  return node;
}

function tokenText(token: Token): string {
  switch (token.t) {
    case "op":
      return token.v;
    case "lp":
      return "(";
    case "rp":
      return ")";
    case "comma":
      return ",";
    default:
      return "value";
  }
}

type Compiled =
  | { ok: true; ast: Node; refs: RefToken[] }
  | { ok: false; error: string; code: FormulaErrorCode };

const compileCache = new Map<string, Compiled>();
const COMPILE_CACHE_LIMIT = 50_000;

function formulaBody(formula: string): string {
  const trimmed = formula.trim();
  return trimmed.startsWith("=") ? trimmed.slice(1) : trimmed;
}

function compile(formula: string): Compiled {
  const cached = compileCache.get(formula);
  if (cached) return cached;
  let result: Compiled;
  try {
    const body = formulaBody(formula);
    if (!body.trim()) throw new FormulaSyntaxError("The formula is empty.");
    const ast = parseTokens(tokenize(body));
    const refs: RefToken[] = [];
    checkNode(ast, refs);
    result = { ok: true, ast, refs };
  } catch (error) {
    if (!(error instanceof FormulaSyntaxError)) throw error;
    result = { ok: false, error: error.message, code: error.code };
  }
  if (compileCache.size >= COMPILE_CACHE_LIMIT) compileCache.clear();
  compileCache.set(formula, result);
  return result;
}

function checkNode(node: Node, refs: RefToken[]): void {
  switch (node.k) {
    case "ref":
      refs.push(node.ref);
      return;
    case "name":
      throw new FormulaSyntaxError(
        `"${node.name}" is not a recognized name. Put text in double quotes or use a cell reference.`,
        "#NAME?",
      );
    case "func": {
      const spec = FUNCTIONS[node.name];
      if (!spec) throw new FormulaSyntaxError(`${node.name} is not a supported function.`, "#NAME?");
      if (node.args.length < spec.min || node.args.length > spec.max) {
        const expected =
          spec.min === spec.max
            ? `${spec.min}`
            : spec.max === Infinity
              ? `at least ${spec.min}`
              : `${spec.min} to ${spec.max}`;
        throw new FormulaSyntaxError(`${node.name} expects ${expected} argument(s), but got ${node.args.length}.`);
      }
      node.args.forEach((arg) => checkNode(arg, refs));
      return;
    }
    case "un":
    case "pct":
      checkNode(node.a, refs);
      return;
    case "bin":
      checkNode(node.l, refs);
      checkNode(node.r, refs);
      return;
    default:
      return;
  }
}

export function validateFormula(formula: string): { ok: true } | { ok: false; error: string } {
  const compiled = compile(formula);
  return compiled.ok ? { ok: true } : { ok: false, error: compiled.error };
}

// ---------------------------------------------------------------------------
// Evaluation context and functions
// ---------------------------------------------------------------------------

type Ctx = {
  ev(node: Node): Val;
  rng(node: Node): RangeVal | FormulaError;
  at(range: RangeVal, rowOffset: number, colOffset: number): FormulaValue;
};

type FnSpec = { min: number; max: number; fn: (args: Node[], ctx: Ctx) => Val };

function scalarOf(value: Val, ctx: Ctx): FormulaValue {
  if (!isRange(value)) return value;
  if (value.r1 === value.r2 && value.c1 === value.c2) return ctx.at(value, 0, 0);
  return VALUE;
}

function sc(ctx: Ctx, node: Node | undefined): FormulaValue {
  if (!node || node.k === "empty") return null;
  return scalarOf(ctx.ev(node), ctx);
}

function numArg(ctx: Ctx, node: Node | undefined, fallback?: number): number | FormulaError {
  if ((!node || node.k === "empty") && fallback !== undefined) return fallback;
  return toNumber(sc(ctx, node));
}

function textArg(ctx: Ctx, node: Node | undefined): string | FormulaError {
  return toText(sc(ctx, node));
}

function boolArg(ctx: Ctx, node: Node | undefined, fallback?: boolean): boolean | FormulaError {
  if ((!node || node.k === "empty") && fallback !== undefined) return fallback;
  return toBool(sc(ctx, node));
}

function present(node: Node | undefined): node is Node {
  return node !== undefined && node.k !== "empty";
}

function rangeRows(range: RangeVal): number {
  return range.r2 - range.r1 + 1;
}

function rangeCols(range: RangeVal): number {
  return range.c2 - range.c1 + 1;
}

/** Calls cb for every value: cells of references/ranges (fromRef=true) or scalar arguments. */
function eachValue(
  ctx: Ctx,
  nodes: Node[],
  cb: (value: FormulaValue, fromRef: boolean) => FormulaError | void,
): FormulaError | null {
  for (const node of nodes) {
    if (node.k === "empty") {
      const result = cb(null, false);
      if (result) return result;
      continue;
    }
    const value = node.k === "ref" ? ctx.rng(node) : ctx.ev(node);
    if (isRange(value)) {
      for (let r = 0; r < rangeRows(value); r++) {
        for (let c = 0; c < rangeCols(value); c++) {
          const result = cb(ctx.at(value, r, c), true);
          if (result) return result;
        }
      }
    } else {
      const result = cb(value, false);
      if (result) return result;
    }
  }
  return null;
}

function numbersOf(ctx: Ctx, nodes: Node[]): number[] | FormulaError {
  const values: number[] = [];
  const error = eachValue(ctx, nodes, (value, fromRef) => {
    if (isFormulaError(value)) return value;
    if (fromRef) {
      if (typeof value === "number") values.push(value);
      return;
    }
    if (value === null) return;
    const n = toNumber(value);
    if (isFormulaError(n)) return n;
    values.push(n);
  });
  return error ?? values;
}

function aggregate(fn: (values: number[]) => Val): FnSpec["fn"] {
  return (args, ctx) => {
    const values = numbersOf(ctx, args);
    return isFormulaError(values) ? values : fn(values);
  };
}

function makeMatcher(criteria: FormulaValue): (value: FormulaValue) => boolean {
  if (isFormulaError(criteria)) return () => false;
  if (typeof criteria === "number") {
    return (value) => numericOf(value) === criteria;
  }
  if (typeof criteria === "boolean") return (value) => value === criteria;
  if (criteria === null) return (value) => value === null || value === "";
  const match = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(criteria);
  const op = match?.[1] ?? "=";
  const rest = match?.[2] ?? "";
  const asNumber = rest.trim() ? parseNumericText(rest) : null;
  if (asNumber !== null) {
    const test = (n: number) =>
      op === "=" ? n === asNumber
      : op === "<>" ? n !== asNumber
      : op === "<" ? n < asNumber
      : op === ">" ? n > asNumber
      : op === "<=" ? n <= asNumber
      : n >= asNumber;
    return (value) => {
      const n = numericOf(value);
      if (n === null) return op === "<>";
      return test(n);
    };
  }
  if (rest === "") {
    if (op === "=") return (value) => value === null || value === "";
    if (op === "<>") return (value) => value !== null && value !== "";
  }
  if (op === "=" || op === "<>") {
    const regex = wildcardRegex(rest, true);
    return (value) => {
      const text = isFormulaError(value) ? null : toText(value);
      const matched = typeof text === "string" && regex.test(text);
      return op === "=" ? matched : !matched;
    };
  }
  const target = rest.toLowerCase();
  return (value) => {
    if (typeof value !== "string") return false;
    const text = value.toLowerCase();
    return op === "<" ? text < target : op === ">" ? text > target : op === "<=" ? text <= target : text >= target;
  };
}

function numericOf(value: FormulaValue): number | null {
  if (typeof value === "number") return value;
  if (typeof value === "string") return parseNumericText(value);
  return null;
}

/** Evaluates (range, criteria) pairs and returns the matching offsets. */
function matchingOffsets(
  ctx: Ctx,
  pairs: Array<[Node, Node]>,
): { rows: number; cols: number; matches: Array<[number, number]> } | FormulaError {
  let rows = -1;
  let cols = -1;
  const ranges: RangeVal[] = [];
  const matchers: Array<(value: FormulaValue) => boolean> = [];
  for (const [rangeNode, criteriaNode] of pairs) {
    const range = ctx.rng(rangeNode);
    if (isFormulaError(range)) return range;
    if (rows < 0) {
      rows = rangeRows(range);
      cols = rangeCols(range);
    } else if (rangeRows(range) !== rows || rangeCols(range) !== cols) {
      return VALUE;
    }
    ranges.push(range);
    matchers.push(makeMatcher(sc(ctx, criteriaNode)));
  }
  const matches: Array<[number, number]> = [];
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      if (ranges.every((range, i) => matchers[i](ctx.at(range, r, c)))) matches.push([r, c]);
    }
  }
  return { rows, cols, matches };
}

function pairsFrom(args: Node[], offset: number): Array<[Node, Node]> | FormulaError {
  const rest = args.slice(offset);
  if (rest.length === 0 || rest.length % 2 !== 0) return VALUE;
  const pairs: Array<[Node, Node]> = [];
  for (let i = 0; i < rest.length; i += 2) pairs.push([rest[i], rest[i + 1]]);
  return pairs;
}

function sumAt(ctx: Ctx, range: RangeVal, matches: Array<[number, number]>): { sum: number; count: number } {
  let sum = 0;
  let count = 0;
  for (const [r, c] of matches) {
    const value = ctx.at(range, r, c);
    if (typeof value === "number") {
      sum += value;
      count++;
    }
  }
  return { sum, count };
}

function resizeTo(range: RangeVal, rows: number, cols: number): RangeVal {
  return { ...range, r2: range.r1 + rows - 1, c2: range.c1 + cols - 1 };
}

function lookupEquals(target: FormulaValue, value: FormulaValue, wildcard: boolean): boolean {
  if (isFormulaError(target) || isFormulaError(value)) return false;
  if (typeof target === "string" && wildcard && /[*?]/.test(target)) {
    return typeof value === "string" && wildcardRegex(target, true).test(value);
  }
  if (target === null) return value === null || value === "";
  if (value === null) return target === "";
  if (typeof target !== typeof value) return false;
  return compareValues(target, value) === 0;
}

function comparable(value: FormulaValue): value is number | string | boolean {
  return value !== null && !isFormulaError(value);
}

/** Position (0-based) in a 1D list of values, Excel MATCH semantics. */
function findPosition(values: FormulaValue[], target: FormulaValue, mode: number): number {
  if (mode === 0) {
    return values.findIndex((value) => lookupEquals(target, value, true));
  }
  if (!comparable(target)) return -1;
  let best = -1;
  for (let i = 0; i < values.length; i++) {
    const value = values[i];
    if (!comparable(value) || typeRank(value) !== typeRank(target)) continue;
    const cmp = compareValues(value, target);
    if (mode > 0) {
      if (cmp <= 0) best = i;
      else break;
    } else if (cmp >= 0) {
      best = i;
    } else {
      break;
    }
  }
  return best;
}

function vectorOf(ctx: Ctx, range: RangeVal): FormulaValue[] | null {
  const rows = rangeRows(range);
  const cols = rangeCols(range);
  if (rows !== 1 && cols !== 1) return null;
  const values: FormulaValue[] = [];
  for (let i = 0; i < Math.max(rows, cols); i++) {
    values.push(rows === 1 ? ctx.at(range, 0, i) : ctx.at(range, i, 0));
  }
  return values;
}

function dateArg(ctx: Ctx, node: Node | undefined): number | FormulaError {
  const n = numArg(ctx, node);
  if (isFormulaError(n)) return n;
  if (n < 0) return NUM;
  return Math.floor(n);
}

function addMonths(serial: number, months: number, endOfMonth: boolean): number {
  const { year, month, day } = serialToDate(serial);
  const targetMonthIndex = month - 1 + months;
  const lastDay = new Date(Date.UTC(year, targetMonthIndex + 1, 0)).getUTCDate();
  const target = new Date(Date.UTC(year, targetMonthIndex, endOfMonth ? lastDay : Math.min(day, lastDay)));
  return dateToSerial(target.getUTCFullYear(), target.getUTCMonth() + 1, target.getUTCDate());
}

function numFn(fn: (...values: number[]) => Val, min: number, max = min, defaults: number[] = []): FnSpec {
  return {
    min,
    max,
    fn: (args, ctx) => {
      const values: number[] = [];
      for (let i = 0; i < max; i++) {
        if (i >= args.length || args[i].k === "empty") {
          if (defaults[i] === undefined) {
            if (i < min) values.push(0);
            continue;
          }
          values.push(defaults[i]);
          continue;
        }
        const n = numArg(ctx, args[i]);
        if (isFormulaError(n)) return n;
        values.push(n);
      }
      return fn(...values);
    },
  };
}

function textFn(fn: (text: string) => Val): FnSpec {
  return {
    min: 1,
    max: 1,
    fn: (args, ctx) => {
      const text = textArg(ctx, args[0]);
      return isFormulaError(text) ? text : fn(text);
    },
  };
}

function logical(combine: (values: boolean[]) => boolean): FnSpec["fn"] {
  return (args, ctx) => {
    const values: boolean[] = [];
    const error = eachValue(ctx, args, (value, fromRef) => {
      if (isFormulaError(value)) return value;
      if (fromRef) {
        if (typeof value === "boolean") values.push(value);
        else if (typeof value === "number") values.push(value !== 0);
        return;
      }
      if (value === null) return;
      const b = toBool(value);
      if (isFormulaError(b)) return b;
      values.push(b);
    });
    if (error) return error;
    if (values.length === 0) return VALUE;
    return combine(values);
  };
}

const FUNCTIONS: Record<string, FnSpec> = {
  SUM: { min: 1, max: Infinity, fn: aggregate((v) => v.reduce((a, b) => a + b, 0)) },
  PRODUCT: { min: 1, max: Infinity, fn: aggregate((v) => (v.length ? v.reduce((a, b) => a * b, 1) : 0)) },
  AVERAGE: {
    min: 1,
    max: Infinity,
    fn: aggregate((v) => (v.length ? v.reduce((a, b) => a + b, 0) / v.length : DIV0)),
  },
  MIN: { min: 1, max: Infinity, fn: aggregate((v) => (v.length ? v.reduce((a, b) => Math.min(a, b)) : 0)) },
  MAX: { min: 1, max: Infinity, fn: aggregate((v) => (v.length ? v.reduce((a, b) => Math.max(a, b)) : 0)) },
  MEDIAN: {
    min: 1,
    max: Infinity,
    fn: aggregate((v) => {
      if (!v.length) return NUM;
      const sorted = [...v].sort((a, b) => a - b);
      const mid = Math.floor(sorted.length / 2);
      return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
    }),
  },
  COUNT: {
    min: 1,
    max: Infinity,
    fn: (args, ctx) => {
      let count = 0;
      eachValue(ctx, args, (value, fromRef) => {
        if (typeof value === "number") count++;
        else if (!fromRef && (typeof value === "boolean" || (typeof value === "string" && parseNumericText(value) !== null))) count++;
      });
      return count;
    },
  },
  COUNTA: {
    min: 1,
    max: Infinity,
    fn: (args, ctx) => {
      let count = 0;
      eachValue(ctx, args, (value, fromRef) => {
        if (fromRef ? value !== null && value !== "" : true) count++;
      });
      return count - args.filter((arg) => arg.k === "empty").length;
    },
  },
  COUNTBLANK: {
    min: 1,
    max: 1,
    fn: (args, ctx) => {
      const range = ctx.rng(args[0]);
      if (isFormulaError(range)) return range;
      let count = 0;
      for (let r = 0; r < rangeRows(range); r++) {
        for (let c = 0; c < rangeCols(range); c++) {
          const value = ctx.at(range, r, c);
          if (value === null || value === "") count++;
        }
      }
      return count;
    },
  },
  COUNTIF: {
    min: 2,
    max: 2,
    fn: (args, ctx) => {
      const result = matchingOffsets(ctx, [[args[0], args[1]]]);
      return isFormulaError(result) ? result : result.matches.length;
    },
  },
  COUNTIFS: {
    min: 2,
    max: Infinity,
    fn: (args, ctx) => {
      const pairs = pairsFrom(args, 0);
      if (isFormulaError(pairs)) return pairs;
      const result = matchingOffsets(ctx, pairs);
      return isFormulaError(result) ? result : result.matches.length;
    },
  },
  SUMIF: {
    min: 2,
    max: 3,
    fn: (args, ctx) => {
      const result = matchingOffsets(ctx, [[args[0], args[1]]]);
      if (isFormulaError(result)) return result;
      const target = present(args[2]) ? ctx.rng(args[2]) : ctx.rng(args[0]);
      if (isFormulaError(target)) return target;
      return sumAt(ctx, resizeTo(target, result.rows, result.cols), result.matches).sum;
    },
  },
  SUMIFS: {
    min: 3,
    max: Infinity,
    fn: (args, ctx) => {
      const target = ctx.rng(args[0]);
      if (isFormulaError(target)) return target;
      const pairs = pairsFrom(args, 1);
      if (isFormulaError(pairs)) return pairs;
      const result = matchingOffsets(ctx, pairs);
      if (isFormulaError(result)) return result;
      if (rangeRows(target) !== result.rows || rangeCols(target) !== result.cols) return VALUE;
      return sumAt(ctx, target, result.matches).sum;
    },
  },
  AVERAGEIF: {
    min: 2,
    max: 3,
    fn: (args, ctx) => {
      const result = matchingOffsets(ctx, [[args[0], args[1]]]);
      if (isFormulaError(result)) return result;
      const target = present(args[2]) ? ctx.rng(args[2]) : ctx.rng(args[0]);
      if (isFormulaError(target)) return target;
      const { sum, count } = sumAt(ctx, resizeTo(target, result.rows, result.cols), result.matches);
      return count ? sum / count : DIV0;
    },
  },
  AVERAGEIFS: {
    min: 3,
    max: Infinity,
    fn: (args, ctx) => {
      const target = ctx.rng(args[0]);
      if (isFormulaError(target)) return target;
      const pairs = pairsFrom(args, 1);
      if (isFormulaError(pairs)) return pairs;
      const result = matchingOffsets(ctx, pairs);
      if (isFormulaError(result)) return result;
      if (rangeRows(target) !== result.rows || rangeCols(target) !== result.cols) return VALUE;
      const { sum, count } = sumAt(ctx, target, result.matches);
      return count ? sum / count : DIV0;
    },
  },
  MINIFS: { min: 3, max: Infinity, fn: (args, ctx) => extremeIfs(args, ctx, (a, b) => Math.min(a, b)) },
  MAXIFS: { min: 3, max: Infinity, fn: (args, ctx) => extremeIfs(args, ctx, (a, b) => Math.max(a, b)) },
  IF: {
    min: 1,
    max: 3,
    fn: (args, ctx) => {
      const condition = boolArg(ctx, args[0]);
      if (isFormulaError(condition)) return condition;
      const branch = condition ? args[1] : args[2];
      if (branch === undefined) return condition ? 0 : false;
      if (branch.k === "empty") return 0;
      return ctx.ev(branch);
    },
  },
  IFS: {
    min: 2,
    max: Infinity,
    fn: (args, ctx) => {
      if (args.length % 2 !== 0) return VALUE;
      for (let i = 0; i < args.length; i += 2) {
        const condition = boolArg(ctx, args[i]);
        if (isFormulaError(condition)) return condition;
        if (condition) return present(args[i + 1]) ? ctx.ev(args[i + 1]) : 0;
      }
      return NA;
    },
  },
  IFERROR: {
    min: 2,
    max: 2,
    fn: (args, ctx) => {
      const value = sc(ctx, args[0]);
      return isFormulaError(value) ? (present(args[1]) ? ctx.ev(args[1]) : 0) : value;
    },
  },
  IFNA: {
    min: 2,
    max: 2,
    fn: (args, ctx) => {
      const value = sc(ctx, args[0]);
      return isFormulaError(value) && value.error === "#N/A" ? (present(args[1]) ? ctx.ev(args[1]) : 0) : value;
    },
  },
  AND: { min: 1, max: Infinity, fn: logical((v) => v.every(Boolean)) },
  OR: { min: 1, max: Infinity, fn: logical((v) => v.some(Boolean)) },
  XOR: { min: 1, max: Infinity, fn: logical((v) => v.filter(Boolean).length % 2 === 1) },
  NOT: {
    min: 1,
    max: 1,
    fn: (args, ctx) => {
      const value = boolArg(ctx, args[0]);
      return isFormulaError(value) ? value : !value;
    },
  },
  ROUND: numFn((n, d) => roundHalfAway(n, Math.trunc(d)), 2),
  ROUNDUP: numFn((n, d) => {
    const digits = Math.trunc(d);
    const factor = 10 ** digits;
    return (Math.sign(n) * Math.ceil(Number((Math.abs(n) * factor).toPrecision(15)))) / factor;
  }, 2),
  ROUNDDOWN: numFn((n, d) => {
    const digits = Math.trunc(d);
    const factor = 10 ** digits;
    return (Math.sign(n) * Math.floor(Number((Math.abs(n) * factor).toPrecision(15)))) / factor;
  }, 2),
  ABS: numFn((n) => Math.abs(n), 1),
  INT: numFn((n) => Math.floor(n), 1),
  MOD: numFn((n, d) => (d === 0 ? DIV0 : n - d * Math.floor(n / d)), 2),
  POWER: numFn((n, p) => {
    const result = n ** p;
    return Number.isFinite(result) ? result : NUM;
  }, 2),
  SQRT: numFn((n) => (n < 0 ? NUM : Math.sqrt(n)), 1),
  CONCAT: {
    min: 1,
    max: Infinity,
    fn: (args, ctx) => {
      let out = "";
      const error = eachValue(ctx, args, (value) => {
        const text = toText(value);
        if (isFormulaError(text)) return text;
        out += text;
      });
      return error ?? out;
    },
  },
  CONCATENATE: {
    min: 1,
    max: Infinity,
    fn: (args, ctx) => {
      let out = "";
      for (const arg of args) {
        const text = textArg(ctx, arg);
        if (isFormulaError(text)) return text;
        out += text;
      }
      return out;
    },
  },
  TEXTJOIN: {
    min: 3,
    max: Infinity,
    fn: (args, ctx) => {
      const delimiter = textArg(ctx, args[0]);
      if (isFormulaError(delimiter)) return delimiter;
      const ignoreEmpty = boolArg(ctx, args[1]);
      if (isFormulaError(ignoreEmpty)) return ignoreEmpty;
      const parts: string[] = [];
      const error = eachValue(ctx, args.slice(2), (value) => {
        const text = toText(value);
        if (isFormulaError(text)) return text;
        if (!ignoreEmpty || text !== "") parts.push(text);
      });
      return error ?? parts.join(delimiter);
    },
  },
  LEFT: {
    min: 1,
    max: 2,
    fn: (args, ctx) => {
      const text = textArg(ctx, args[0]);
      const n = numArg(ctx, args[1], 1);
      if (isFormulaError(text)) return text;
      if (isFormulaError(n)) return n;
      return n < 0 ? VALUE : text.slice(0, Math.floor(n));
    },
  },
  RIGHT: {
    min: 1,
    max: 2,
    fn: (args, ctx) => {
      const text = textArg(ctx, args[0]);
      const n = numArg(ctx, args[1], 1);
      if (isFormulaError(text)) return text;
      if (isFormulaError(n)) return n;
      if (n < 0) return VALUE;
      const count = Math.floor(n);
      return count === 0 ? "" : text.slice(-count);
    },
  },
  MID: {
    min: 3,
    max: 3,
    fn: (args, ctx) => {
      const text = textArg(ctx, args[0]);
      const start = numArg(ctx, args[1]);
      const n = numArg(ctx, args[2]);
      if (isFormulaError(text)) return text;
      if (isFormulaError(start)) return start;
      if (isFormulaError(n)) return n;
      if (start < 1 || n < 0) return VALUE;
      return text.substr(Math.floor(start) - 1, Math.floor(n));
    },
  },
  LEN: textFn((text) => text.length),
  UPPER: textFn((text) => text.toUpperCase()),
  LOWER: textFn((text) => text.toLowerCase()),
  PROPER: textFn((text) => text.toLowerCase().replace(/(^|[^a-z])([a-z])/g, (_, before: string, letter: string) => before + letter.toUpperCase())),
  TRIM: textFn((text) => text.replace(/ +/g, " ").trim()),
  SUBSTITUTE: {
    min: 3,
    max: 4,
    fn: (args, ctx) => {
      const text = textArg(ctx, args[0]);
      const oldText = textArg(ctx, args[1]);
      const newText = textArg(ctx, args[2]);
      if (isFormulaError(text)) return text;
      if (isFormulaError(oldText)) return oldText;
      if (isFormulaError(newText)) return newText;
      if (oldText === "") return text;
      if (!present(args[3])) return text.split(oldText).join(newText);
      const instance = numArg(ctx, args[3]);
      if (isFormulaError(instance)) return instance;
      if (instance < 1) return VALUE;
      let index = -1;
      for (let i = 0; i < Math.floor(instance); i++) {
        index = text.indexOf(oldText, index + 1);
        if (index < 0) return text;
      }
      return text.slice(0, index) + newText + text.slice(index + oldText.length);
    },
  },
  FIND: {
    min: 2,
    max: 3,
    fn: (args, ctx) => {
      const find = textArg(ctx, args[0]);
      const within = textArg(ctx, args[1]);
      const start = numArg(ctx, args[2], 1);
      if (isFormulaError(find)) return find;
      if (isFormulaError(within)) return within;
      if (isFormulaError(start)) return start;
      if (start < 1 || start > within.length + 1) return VALUE;
      const index = within.indexOf(find, Math.floor(start) - 1);
      return index < 0 ? VALUE : index + 1;
    },
  },
  SEARCH: {
    min: 2,
    max: 3,
    fn: (args, ctx) => {
      const find = textArg(ctx, args[0]);
      const within = textArg(ctx, args[1]);
      const start = numArg(ctx, args[2], 1);
      if (isFormulaError(find)) return find;
      if (isFormulaError(within)) return within;
      if (isFormulaError(start)) return start;
      if (start < 1 || start > within.length + 1) return VALUE;
      const offset = Math.floor(start) - 1;
      const match = wildcardRegex(find, false).exec(within.slice(offset));
      return match ? match.index + offset + 1 : VALUE;
    },
  },
  TEXT: {
    min: 2,
    max: 2,
    fn: (args, ctx) => {
      const value = sc(ctx, args[0]);
      const format = textArg(ctx, args[1]);
      if (isFormulaError(value)) return value;
      if (isFormulaError(format)) return format;
      if (typeof value === "string") {
        const n = parseNumericText(value);
        if (n === null) return value;
        return formatNumber(n, format);
      }
      const n = toNumber(value);
      return isFormulaError(n) ? n : formatNumber(n, format);
    },
  },
  VALUE: {
    min: 1,
    max: 1,
    fn: (args, ctx) => {
      const value = sc(ctx, args[0]);
      if (isFormulaError(value)) return value;
      if (typeof value === "number") return value;
      if (typeof value === "boolean") return VALUE;
      const n = parseNumericText(value ?? "0");
      return n === null ? VALUE : n;
    },
  },
  TODAY: { min: 0, max: 0, fn: () => todaySerial() },
  NOW: {
    min: 0,
    max: 0,
    fn: () => {
      const now = new Date();
      const seconds = now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds();
      return todaySerial() + seconds / 86_400;
    },
  },
  DATE: numFn((y, m, d) => {
    let year = Math.trunc(y);
    if (year >= 0 && year < 1900) year += 1900;
    if (year < 0 || year > 9999) return NUM;
    const date = new Date(Date.UTC(year, Math.trunc(m) - 1, Math.trunc(d)));
    const serial = dateToSerial(date.getUTCFullYear(), date.getUTCMonth() + 1, date.getUTCDate());
    return serial < 0 ? NUM : serial;
  }, 3),
  YEAR: { min: 1, max: 1, fn: (args, ctx) => withDate(ctx, args[0], (d) => d.year) },
  MONTH: { min: 1, max: 1, fn: (args, ctx) => withDate(ctx, args[0], (d) => d.month) },
  DAY: { min: 1, max: 1, fn: (args, ctx) => withDate(ctx, args[0], (d) => d.day) },
  WEEKDAY: {
    min: 1,
    max: 2,
    fn: (args, ctx) => {
      const serial = dateArg(ctx, args[0]);
      const type = numArg(ctx, args[1], 1);
      if (isFormulaError(serial)) return serial;
      if (isFormulaError(type)) return type;
      const { year, month, day } = serialToDate(serial);
      const weekday = new Date(Date.UTC(year, month - 1, day)).getUTCDay(); // 0 = Sunday
      if (type === 1) return weekday + 1;
      if (type === 2) return ((weekday + 6) % 7) + 1;
      if (type === 3) return (weekday + 6) % 7;
      return NUM;
    },
  },
  EOMONTH: {
    min: 2,
    max: 2,
    fn: (args, ctx) => {
      const serial = dateArg(ctx, args[0]);
      const months = numArg(ctx, args[1]);
      if (isFormulaError(serial)) return serial;
      if (isFormulaError(months)) return months;
      return addMonths(serial, Math.trunc(months), true);
    },
  },
  EDATE: {
    min: 2,
    max: 2,
    fn: (args, ctx) => {
      const serial = dateArg(ctx, args[0]);
      const months = numArg(ctx, args[1]);
      if (isFormulaError(serial)) return serial;
      if (isFormulaError(months)) return months;
      return addMonths(serial, Math.trunc(months), false);
    },
  },
  DATEDIF: {
    min: 3,
    max: 3,
    fn: (args, ctx) => {
      const start = dateArg(ctx, args[0]);
      const end = dateArg(ctx, args[1]);
      const unit = textArg(ctx, args[2]);
      if (isFormulaError(start)) return start;
      if (isFormulaError(end)) return end;
      if (isFormulaError(unit)) return unit;
      if (start > end) return NUM;
      const s = serialToDate(start);
      const e = serialToDate(end);
      const months = (e.year - s.year) * 12 + (e.month - s.month) - (e.day < s.day ? 1 : 0);
      switch (unit.toUpperCase()) {
        case "D":
          return end - start;
        case "M":
          return months;
        case "Y":
          return Math.floor(months / 12);
        case "YM":
          return months % 12;
        case "MD": {
          if (e.day >= s.day) return e.day - s.day;
          const previous = new Date(Date.UTC(e.year, e.month - 2, s.day));
          return end - dateToSerial(previous.getUTCFullYear(), previous.getUTCMonth() + 1, previous.getUTCDate());
        }
        case "YD": {
          let anchor = dateToSerial(e.year, s.month, s.day);
          if (anchor > end) anchor = dateToSerial(e.year - 1, s.month, s.day);
          return end - anchor;
        }
        default:
          return NUM;
      }
    },
  },
  DAYS: {
    min: 2,
    max: 2,
    fn: (args, ctx) => {
      const end = dateArg(ctx, args[0]);
      const start = dateArg(ctx, args[1]);
      if (isFormulaError(end)) return end;
      if (isFormulaError(start)) return start;
      return end - start;
    },
  },
  VLOOKUP: { min: 3, max: 4, fn: (args, ctx) => tableLookup(args, ctx, "v") },
  HLOOKUP: { min: 3, max: 4, fn: (args, ctx) => tableLookup(args, ctx, "h") },
  XLOOKUP: {
    min: 3,
    max: 6,
    fn: (args, ctx) => {
      const target = sc(ctx, args[0]);
      if (isFormulaError(target)) return target;
      const lookupRange = ctx.rng(args[1]);
      const returnRange = ctx.rng(args[2]);
      if (isFormulaError(lookupRange)) return lookupRange;
      if (isFormulaError(returnRange)) return returnRange;
      const values = vectorOf(ctx, lookupRange);
      if (!values) return VALUE;
      const matchMode = numArg(ctx, args[4], 0);
      const searchMode = numArg(ctx, args[5], 1);
      if (isFormulaError(matchMode)) return matchMode;
      if (isFormulaError(searchMode)) return searchMode;
      const order = values.map((_, i) => i);
      if (searchMode < 0) order.reverse();
      let found = -1;
      if (matchMode === 0 || matchMode === 2) {
        found = order.find((i) => lookupEquals(target, values[i], matchMode === 2)) ?? -1;
      } else if (matchMode === -1 || matchMode === 1) {
        found = order.find((i) => lookupEquals(target, values[i], false)) ?? -1;
        if (found < 0 && comparable(target)) {
          for (const i of order) {
            const value = values[i];
            if (!comparable(value) || typeRank(value) !== typeRank(target)) continue;
            const cmp = compareValues(value, target);
            if ((matchMode === -1 && cmp < 0) || (matchMode === 1 && cmp > 0)) {
              if (found < 0 || compareValues(value, values[found] as number | string | boolean) * matchMode < 0) {
                found = i;
              }
            }
          }
        }
      } else {
        return VALUE;
      }
      if (found < 0) return present(args[3]) ? ctx.ev(args[3]) : NA;
      const horizontal = rangeRows(lookupRange) === 1 && rangeCols(lookupRange) > 1;
      if (horizontal) {
        if (rangeCols(returnRange) !== values.length) return VALUE;
        return ctx.at(returnRange, 0, found);
      }
      if (rangeRows(returnRange) !== values.length) return VALUE;
      return ctx.at(returnRange, found, 0);
    },
  },
  INDEX: {
    min: 2,
    max: 3,
    fn: (args, ctx) => {
      const range = ctx.rng(args[0]);
      if (isFormulaError(range)) return range;
      const rowArg = numArg(ctx, args[1], 0);
      const colArg = numArg(ctx, args[2], 0);
      if (isFormulaError(rowArg)) return rowArg;
      if (isFormulaError(colArg)) return colArg;
      let row = Math.trunc(rowArg);
      let col = Math.trunc(colArg);
      if (!present(args[2]) && rangeRows(range) === 1) {
        col = row;
        row = 1;
      }
      if (!present(args[2]) && rangeCols(range) === 1) col = 1;
      if (row < 1 || col < 1) return row < 0 || col < 0 ? VALUE : VALUE;
      if (row > rangeRows(range) || col > rangeCols(range)) return REF;
      return ctx.at(range, row - 1, col - 1);
    },
  },
  MATCH: {
    min: 2,
    max: 3,
    fn: (args, ctx) => {
      const target = sc(ctx, args[0]);
      if (isFormulaError(target)) return target;
      const range = ctx.rng(args[1]);
      if (isFormulaError(range)) return range;
      const values = vectorOf(ctx, range);
      if (!values) return NA;
      const mode = numArg(ctx, args[2], 1);
      if (isFormulaError(mode)) return mode;
      const position = findPosition(values, target, Math.sign(mode));
      return position < 0 ? NA : position + 1;
    },
  },
  ISBLANK: { min: 1, max: 1, fn: (args, ctx) => sc(ctx, args[0]) === null },
  ISNUMBER: { min: 1, max: 1, fn: (args, ctx) => typeof sc(ctx, args[0]) === "number" },
  ISTEXT: { min: 1, max: 1, fn: (args, ctx) => typeof sc(ctx, args[0]) === "string" },
  ISERROR: { min: 1, max: 1, fn: (args, ctx) => isFormulaError(sc(ctx, args[0])) },
};

function extremeIfs(args: Node[], ctx: Ctx, pick: (a: number, b: number) => number): Val {
  const target = ctx.rng(args[0]);
  if (isFormulaError(target)) return target;
  const pairs = pairsFrom(args, 1);
  if (isFormulaError(pairs)) return pairs;
  const result = matchingOffsets(ctx, pairs);
  if (isFormulaError(result)) return result;
  if (rangeRows(target) !== result.rows || rangeCols(target) !== result.cols) return VALUE;
  const values: number[] = [];
  for (const [r, c] of result.matches) {
    const value = ctx.at(target, r, c);
    if (typeof value === "number") values.push(value);
  }
  return values.length ? values.reduce(pick) : 0;
}

function withDate(
  ctx: Ctx,
  node: Node | undefined,
  pick: (date: { year: number; month: number; day: number }) => number,
): Val {
  const serial = dateArg(ctx, node);
  return isFormulaError(serial) ? serial : pick(serialToDate(serial));
}

function tableLookup(args: Node[], ctx: Ctx, direction: "v" | "h"): Val {
  const target = sc(ctx, args[0]);
  if (isFormulaError(target)) return target;
  const table = ctx.rng(args[1]);
  if (isFormulaError(table)) return table;
  const indexArg = numArg(ctx, args[2]);
  if (isFormulaError(indexArg)) return indexArg;
  const approximate = boolArg(ctx, args[3], true);
  if (isFormulaError(approximate)) return approximate;
  const index = Math.trunc(indexArg);
  const length = direction === "v" ? rangeRows(table) : rangeCols(table);
  const breadth = direction === "v" ? rangeCols(table) : rangeRows(table);
  if (index < 1) return VALUE;
  if (index > breadth) return REF;
  const keys: FormulaValue[] = [];
  for (let i = 0; i < length; i++) {
    keys.push(direction === "v" ? ctx.at(table, i, 0) : ctx.at(table, 0, i));
  }
  const position = findPosition(keys, target, approximate ? 1 : 0);
  if (position < 0) return NA;
  return direction === "v" ? ctx.at(table, position, index - 1) : ctx.at(table, index - 1, position);
}

export const FUNCTION_NAMES: string[] = Object.keys(FUNCTIONS).sort();

// ---------------------------------------------------------------------------
// Calculator
// ---------------------------------------------------------------------------

type Calculator = {
  getValue(sheetId: string, row: number, col: number): FormulaValue;
  evaluate(sheetId: string, formula: string, at?: { row: number; col: number }): FormulaValue;
};

function literal(value: CellValue | undefined): FormulaValue {
  if (value === undefined || value === null) return null;
  if (typeof value === "number") return Number.isFinite(value) ? value : NUM;
  return value;
}

export function createCalculator(workbook: Workbook): Calculator {
  const sheetsById = new Map<string, Sheet>();
  const sheetsByName = new Map<string, Sheet>();
  for (const sheet of workbook.sheets) {
    sheetsById.set(sheet.id, sheet);
    sheetsByName.set(sheet.name.toLowerCase(), sheet);
  }
  const memo = new Map<string, FormulaValue>();
  const inProgress = new Set<string>();
  const extents = new Map<string, { rows: number; cols: number }>();
  const formulaCells = new Map<string, Array<[number, number]>>();
  let depth = 0;

  function extentOf(sheet: Sheet) {
    let extent = extents.get(sheet.id);
    if (!extent) {
      let rows = 0;
      let cols = 0;
      for (const [address, cell] of Object.entries(sheet.cells)) {
        if (cell.v === undefined && cell.f === undefined) continue;
        const ref = parseA1(address);
        if (!ref) continue;
        rows = Math.max(rows, ref.row + 1);
        cols = Math.max(cols, ref.col + 1);
      }
      extent = { rows, cols };
      extents.set(sheet.id, extent);
    }
    return extent;
  }

  function formulasOf(sheet: Sheet) {
    let list = formulaCells.get(sheet.id);
    if (!list) {
      list = [];
      for (const [address, cell] of Object.entries(sheet.cells)) {
        if (!cell.f) continue;
        const ref = parseA1(address);
        if (ref) list.push([ref.row, ref.col]);
      }
      formulaCells.set(sheet.id, list);
    }
    return list;
  }

  function resolveSheet(ref: RefToken, current: Sheet): Sheet | null {
    if (ref.sheet === null) return current;
    return sheetsByName.get(ref.sheet.toLowerCase()) ?? null;
  }

  function refBounds(ref: RefToken, sheet: Sheet) {
    const extent = extentOf(sheet);
    if (ref.kind === "cols") {
      const lastRow = Math.max(0, Math.min(sheet.rowCount, extent.rows) - 1);
      return {
        r1: 0,
        r2: lastRow,
        c1: Math.min(ref.start.col!, ref.end.col!),
        c2: Math.max(ref.start.col!, ref.end.col!),
      };
    }
    if (ref.kind === "rows") {
      const lastCol = Math.max(0, Math.min(sheet.colCount, extent.cols) - 1);
      return {
        r1: Math.min(ref.start.row!, ref.end.row!),
        r2: Math.max(ref.start.row!, ref.end.row!),
        c1: 0,
        c2: lastCol,
      };
    }
    return {
      r1: Math.min(ref.start.row!, ref.end.row!),
      r2: Math.max(ref.start.row!, ref.end.row!),
      c1: Math.min(ref.start.col!, ref.end.col!),
      c2: Math.max(ref.start.col!, ref.end.col!),
    };
  }

  function cellValue(sheet: Sheet, row: number, col: number): FormulaValue {
    const address = colToLetters(col) + (row + 1);
    const cell = sheet.cells[address];
    if (!cell) return null;
    if (!cell.f) return literal(cell.v);
    const key = `${sheet.id}!${address}`;
    const cached = memo.get(key);
    if (cached !== undefined) return cached;
    if (inProgress.has(key)) return CIRC;
    if (depth === 0) {
      prewarm([[sheet, row, col]]);
      const warmed = memo.get(key);
      if (warmed !== undefined) return warmed;
    }
    return computeCell(sheet, address, key, cell.f);
  }

  function computeCell(sheet: Sheet, address: string, key: string, formula: string): FormulaValue {
    inProgress.add(key);
    depth++;
    let result: FormulaValue;
    try {
      result = evaluateIn(sheet, formula);
    } finally {
      depth--;
      inProgress.delete(key);
    }
    memo.set(key, result);
    return result;
  }

  function precedentsOf(sheet: Sheet, formula: string): Array<[Sheet, number, number]> {
    const compiled = compile(formula);
    if (!compiled.ok) return [];
    const out: Array<[Sheet, number, number]> = [];
    for (const ref of compiled.refs) {
      const target = resolveSheet(ref, sheet);
      if (!target) continue;
      const bounds = refBounds(ref, target);
      const size = (bounds.r2 - bounds.r1 + 1) * (bounds.c2 - bounds.c1 + 1);
      const formulas = formulasOf(target);
      if (size <= formulas.length) {
        for (let r = bounds.r1; r <= bounds.r2; r++) {
          for (let c = bounds.c1; c <= bounds.c2; c++) {
            if (target.cells[colToLetters(c) + (r + 1)]?.f) out.push([target, r, c]);
          }
        }
      } else {
        for (const [r, c] of formulas) {
          if (r >= bounds.r1 && r <= bounds.r2 && c >= bounds.c1 && c <= bounds.c2) out.push([target, r, c]);
        }
      }
    }
    return out;
  }

  /** Evaluates dependencies bottom-up without deep recursion (long formula chains). */
  function prewarm(start: Array<[Sheet, number, number]>): void {
    type Frame = { sheet: Sheet; row: number; col: number; expanded: boolean };
    const stack: Frame[] = start.map(([sheet, row, col]) => ({ sheet, row, col, expanded: false }));
    const visiting = new Set<string>();
    while (stack.length) {
      const frame = stack.pop()!;
      const address = colToLetters(frame.col) + (frame.row + 1);
      const key = `${frame.sheet.id}!${address}`;
      if (memo.has(key)) continue;
      const cell = frame.sheet.cells[address];
      if (!cell?.f) continue;
      if (!frame.expanded) {
        if (visiting.has(key)) continue;
        visiting.add(key);
        stack.push({ ...frame, expanded: true });
        for (const [sheet, row, col] of precedentsOf(frame.sheet, cell.f)) {
          const precedentKey = `${sheet.id}!${colToLetters(col)}${row + 1}`;
          if (!memo.has(precedentKey) && !visiting.has(precedentKey)) {
            stack.push({ sheet, row, col, expanded: false });
          }
        }
      } else if (!inProgress.has(key)) {
        computeCell(frame.sheet, address, key, cell.f);
      }
    }
  }

  function evaluateIn(sheet: Sheet, formula: string): FormulaValue {
    const compiled = compile(formula);
    if (!compiled.ok) return ERRORS[compiled.code];
    const ctx: Ctx = {
      ev: (node) => evalNode(node, ctx, sheet),
      rng: (node) => {
        if (node.k === "ref") {
          const target = resolveSheet(node.ref, sheet);
          if (!target) return REF;
          return { t: "range", sheet: target, ...refBounds(node.ref, target) };
        }
        const value = evalNode(node, ctx, sheet);
        if (isRange(value)) return value;
        return isFormulaError(value) ? value : VALUE;
      },
      at: (range, r, c) => cellValue(range.sheet, range.r1 + r, range.c1 + c),
    };
    let value = scalarOf(evalNode(compiled.ast, ctx, sheet), ctx);
    if (typeof value === "number") {
      if (!Number.isFinite(value)) value = NUM;
      else if (Object.is(value, -0)) value = 0;
    }
    return value;
  }

  function evalNode(node: Node, ctx: Ctx, sheet: Sheet): Val {
    switch (node.k) {
      case "num":
        return node.v;
      case "str":
        return node.v;
      case "bool":
        return node.v;
      case "err":
        return ERRORS[node.v];
      case "empty":
        return null;
      case "name":
        return NAME;
      case "ref": {
        const target = resolveSheet(node.ref, sheet);
        if (!target) return REF;
        if (node.ref.kind === "cell") return cellValue(target, node.ref.start.row!, node.ref.start.col!);
        return { t: "range", sheet: target, ...refBounds(node.ref, target) };
      }
      case "func":
        return FUNCTIONS[node.name].fn(node.args, ctx);
      case "pct": {
        const n = toNumber(scalarOf(evalNode(node.a, ctx, sheet), ctx));
        return isFormulaError(n) ? n : n / 100;
      }
      case "un": {
        const n = toNumber(scalarOf(evalNode(node.a, ctx, sheet), ctx));
        if (isFormulaError(n)) return n;
        return node.op === "-" ? -n : n;
      }
      case "bin": {
        const left = scalarOf(evalNode(node.l, ctx, sheet), ctx);
        if (isFormulaError(left)) return left;
        const right = scalarOf(evalNode(node.r, ctx, sheet), ctx);
        if (isFormulaError(right)) return right;
        return binaryOp(node.op, left, right);
      }
    }
  }

  return {
    getValue(sheetId, row, col) {
      const sheet = sheetsById.get(sheetId);
      if (!sheet) return REF;
      return cellValue(sheet, row, col);
    },
    evaluate(sheetId, formula) {
      const sheet = sheetsById.get(sheetId);
      if (!sheet) return REF;
      const compiled = compile(formula);
      if (!compiled.ok) return ERRORS[compiled.code];
      if (depth === 0) prewarm(precedentsOf(sheet, formula));
      depth++;
      try {
        return evaluateIn(sheet, formula);
      } finally {
        depth--;
      }
    },
  };
}

function binaryOp(op: string, left: number | string | boolean | null, right: number | string | boolean | null): FormulaValue {
  switch (op) {
    case "&": {
      const a = toText(left);
      const b = toText(right);
      if (isFormulaError(a)) return a;
      if (isFormulaError(b)) return b;
      return a + b;
    }
    case "=":
      return compareValues(left, right) === 0;
    case "<>":
      return compareValues(left, right) !== 0;
    case "<":
      return compareValues(left, right) < 0;
    case ">":
      return compareValues(left, right) > 0;
    case "<=":
      return compareValues(left, right) <= 0;
    case ">=":
      return compareValues(left, right) >= 0;
    default: {
      const a = toNumber(left);
      if (isFormulaError(a)) return a;
      const b = toNumber(right);
      if (isFormulaError(b)) return b;
      switch (op) {
        case "+":
          return a + b;
        case "-":
          return a - b;
        case "*":
          return a * b;
        case "/":
          return b === 0 ? DIV0 : a / b;
        case "^": {
          if (a === 0 && b < 0) return DIV0;
          const result = a ** b;
          return Number.isFinite(result) ? result : NUM;
        }
        default:
          return VALUE;
      }
    }
  }
}

// ---------------------------------------------------------------------------
// Formula rewriting
// ---------------------------------------------------------------------------

function formatSheetPrefix(name: string): string {
  const plain = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) && !/^(TRUE|FALSE)$/i.test(name);
  return plain ? `${name}!` : `'${name.replace(/'/g, "''")}'!`;
}

function serializePart(part: RefPart): string {
  let out = "";
  if (part.col !== undefined) out += (part.colAbs ? "$" : "") + colToLetters(part.col);
  if (part.row !== undefined) out += (part.rowAbs ? "$" : "") + (part.row + 1);
  return out;
}

function serializeRef(ref: RefToken): string {
  const prefix = ref.sheet === null ? "" : formatSheetPrefix(ref.sheet);
  if (ref.kind === "cell") return prefix + serializePart(ref.start);
  return `${prefix}${serializePart(ref.start)}:${serializePart(ref.end)}`;
}

/** Rewrites each reference; the callback returns replacement text or null to keep it. */
function rewriteRefs(formula: string, rewrite: (ref: RefToken) => string | null): string {
  const leading = formula.match(/^\s*=?/)?.[0] ?? "";
  const body = formula.slice(leading.length);
  let tokens: Token[];
  try {
    tokens = tokenize(body);
  } catch {
    return formula;
  }
  let out = "";
  let cursor = 0;
  for (const token of tokens) {
    if (token.t !== "ref") continue;
    const replacement = rewrite(token.ref);
    if (replacement === null) continue;
    out += body.slice(cursor, token.start) + replacement;
    cursor = token.end;
  }
  return leading + out + body.slice(cursor);
}

export function translateFormula(formula: string, dRow: number, dCol: number): string {
  if (dRow === 0 && dCol === 0) return formula;
  return rewriteRefs(formula, (ref) => {
    const shift = (part: RefPart): RefPart | null => {
      const next = { ...part };
      if (next.row !== undefined && !next.rowAbs) next.row += dRow;
      if (next.col !== undefined && !next.colAbs) next.col += dCol;
      if ((next.row !== undefined && next.row < 0) || (next.col !== undefined && next.col < 0)) return null;
      return next;
    };
    const start = shift(ref.start);
    const end = ref.kind === "cell" ? start : shift(ref.end);
    if (!start || !end) return "#REF!";
    return serializeRef({ ...ref, start, end });
  });
}

function adjustSpan(a: number, b: number, index: number, count: number): [number, number] | null {
  if (count > 0) {
    return [a >= index ? a + count : a, b >= index ? b + count : b];
  }
  const n = -count;
  const last = index + n - 1;
  if (a >= index && b <= last) return null;
  const nextA = a < index ? a : a > last ? a - n : index;
  const nextB = b < index ? b : b > last ? b - n : index - 1;
  return nextA <= nextB ? [nextA, nextB] : null;
}

export function adjustFormulaForStructuralChange(
  formula: string,
  change: {
    formulaSheetName: string;
    targetSheetName: string;
    axis: "row" | "col";
    index: number;
    count: number;
  },
): string {
  if (change.count === 0) return formula;
  const target = change.targetSheetName.toLowerCase();
  return rewriteRefs(formula, (ref) => {
    const sheetName = (ref.sheet ?? change.formulaSheetName).toLowerCase();
    if (sheetName !== target) return null;
    const key = change.axis === "row" ? "row" : "col";
    if (ref.start[key] === undefined) return null; // e.g. whole columns on a row change
    const a = ref.start[key]!;
    const b = ref.end[key]!;
    const lo = Math.min(a, b);
    const hi = Math.max(a, b);
    const span = adjustSpan(lo, hi, change.index, change.count);
    if (!span) return "#REF!";
    if (span[0] === lo && span[1] === hi) return null;
    const startIsLo = a <= b;
    const start = { ...ref.start, [key]: startIsLo ? span[0] : span[1] };
    const end = { ...ref.end, [key]: startIsLo ? span[1] : span[0] };
    if (ref.kind === "cell") return serializeRef({ ...ref, start, end: start });
    return serializeRef({ ...ref, start, end });
  });
}

export function renameSheetInFormula(formula: string, oldName: string, newName: string): string {
  const lower = oldName.toLowerCase();
  return rewriteRefs(formula, (ref) =>
    ref.sheet !== null && ref.sheet.toLowerCase() === lower ? serializeRef({ ...ref, sheet: newName }) : null,
  );
}

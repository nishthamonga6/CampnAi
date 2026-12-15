// Renders cell values with Excel-style number format codes for display.
// Supports the common subset: General, @, 0 / 0.00 / #,##0 (incl. Indian
// #,##,##0 grouping), currency symbols and quoted literals, %, sections
// (positive;negative;zero;text), [Color] tags, [$sym-locale], dates and times.

import type { CellValue } from "./types.ts";

const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

export const NUMBER_FORMAT_PRESETS: Record<string, string> = {
  general: "General",
  text: "@",
  number: "#,##0.00",
  integer: "#,##0",
  number_0dp: "#,##0",
  number_2dp: "#,##0.00",
  currency: "$#,##0.00",
  currency_usd: "$#,##0.00",
  currency_inr: "[$₹-4009]#,##,##0.00",
  currency_eur: "€#,##0.00",
  currency_gbp: "£#,##0.00",
  accounting: '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
  percent: "0%",
  percent_1dp: "0.0%",
  percent_2dp: "0.00%",
  date: "yyyy-mm-dd",
  date_iso: "yyyy-mm-dd",
  date_us: "mm/dd/yyyy",
  date_uk: "dd/mm/yyyy",
  date_short: "dd-mmm-yyyy",
  date_long: "mmmm d, yyyy",
  datetime: "yyyy-mm-dd hh:mm",
  time: "hh:mm AM/PM",
  scientific: "0.00E+00",
};

export function resolveNumberFormat(format: string): string {
  const preset = NUMBER_FORMAT_PRESETS[format.trim().toLowerCase()];
  return preset ?? format;
}

/** Excel serial (1900 date system, with the 1900 leap-year bug) -> UTC Date. */
export function serialToDate(serial: number): Date {
  const days = Math.floor(serial);
  const ms = Math.round((serial - days) * 86_400_000);
  // Serial 60 is the fictitious 1900-02-29; serials after it are shifted by one.
  const offset = days > 60 ? days - 1 : days;
  return new Date(Date.UTC(1899, 11, 31) + offset * 86_400_000 + ms);
}

export function dateToSerial(year: number, month: number, day: number): number {
  const utc = Date.UTC(year, month - 1, day);
  const base = Date.UTC(1899, 11, 31);
  const days = Math.round((utc - base) / 86_400_000);
  return days >= 60 ? days + 1 : days;
}

/** Parses common date strings into an Excel serial, or null. */
export function parseDateString(text: string, order: "DMY" | "MDY" | "auto" = "auto"): number | null {
  const value = text.trim();
  let match = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(value);
  if (match) {
    const serial = validDate(+match[1], +match[2], +match[3]);
    if (serial === null) return null;
    return serial + timeFraction(match[4], match[5], match[6]);
  }
  match = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$/.exec(value);
  if (match) {
    let a = +match[1];
    let b = +match[2];
    let year = +match[3];
    if (year < 100) year += year < 50 ? 2000 : 1900;
    // In "auto", treat the first part as the day only when it cannot be a month.
    const dmy = order === "DMY" || (order === "auto" && a > 12);
    if (dmy) [a, b] = [b, a];
    return validDate(year, a, b);
  }
  match = /^(\d{1,2})[ -]([A-Za-z]{3,9})[ -,]*(\d{4})$/.exec(value);
  if (match) {
    const month = monthIndex(match[2]);
    return month ? validDate(+match[3], month, +match[1]) : null;
  }
  match = /^([A-Za-z]{3,9})\.? (\d{1,2}),? (\d{4})$/.exec(value);
  if (match) {
    const month = monthIndex(match[1]);
    return month ? validDate(+match[3], month, +match[2]) : null;
  }
  return null;
}

function timeFraction(h?: string, m?: string, s?: string) {
  if (!h) return 0;
  return (+h * 3600 + +(m ?? 0) * 60 + +(s ?? 0)) / 86_400;
}

function monthIndex(name: string): number | null {
  const lower = name.toLowerCase().slice(0, 3);
  const index = MONTHS.findIndex((m) => m.toLowerCase().startsWith(lower));
  return index >= 0 ? index + 1 : null;
}

function validDate(year: number, month: number, day: number): number | null {
  if (month < 1 || month > 12 || day < 1 || day > 31 || year < 1900 || year > 9999) return null;
  const date = new Date(Date.UTC(year, month - 1, day));
  if (date.getUTCMonth() !== month - 1) return null;
  return dateToSerial(year, month, day);
}

/** Parses "$1,200.50", "(300)", "45%", "₹ 1,00,000" into a number, or null. */
export function parseNumberString(text: string): number | null {
  let value = text.trim();
  if (!value) return null;
  let negative = false;
  if (/^\(.*\)$/.test(value)) {
    negative = true;
    value = value.slice(1, -1);
  }
  const percent = value.endsWith("%");
  if (percent) value = value.slice(0, -1);
  value = value.replace(/^[-+]?\s*(?:[$€£¥₹]|rs\.?|inr|usd)\s*/i, (m) => (m.trim().startsWith("-") ? "-" : ""));
  value = value.replace(/\s*(?:[$€£¥₹]|inr|usd)$/i, "");
  if (!/^[-+]?(\d{1,3}(,\d{2,3})*|\d+)(\.\d+)?$/.test(value) && !/^[-+]?\.\d+$/.test(value)) {
    return null;
  }
  const number = Number(value.replace(/,/g, ""));
  if (!Number.isFinite(number)) return null;
  const signed = negative ? -number : number;
  return percent ? signed / 100 : signed;
}

export function isDateFormat(format: string | undefined): boolean {
  if (!format) return false;
  const stripped = format.replace(/"[^"]*"|\[[^\]]*\]|\\./g, "");
  return /[dy]/i.test(stripped) || (/m/i.test(stripped) && /[hs]/i.test(stripped)) || /h/i.test(stripped);
}

export function formatCellValue(value: CellValue | { error: string }, format?: string): string {
  if (value === null || value === undefined) return "";
  if (typeof value === "object") return value.error;
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  const code = format ? resolveNumberFormat(format) : "General";
  if (typeof value === "string") {
    const sections = splitSections(code);
    const textSection = sections[3] ?? (sections.length === 1 && sections[0].includes("@") ? sections[0] : null);
    return textSection ? applyText(textSection, value) : value;
  }
  if (!Number.isFinite(value)) return String(value);
  if (code === "General" || code === "") return formatGeneral(value);
  if (code === "@") return formatGeneral(value);

  const sections = splitSections(code);
  let section = sections[0];
  let number = value;
  if (value < 0 && sections[1] !== undefined) {
    section = sections[1];
    number = Math.abs(value);
  } else if (value === 0 && sections[2] !== undefined) {
    section = sections[2];
  }
  section = section.replace(/\[(?:Red|Black|Blue|Green|White|Yellow|Cyan|Magenta|Color\s*\d+)\]/gi, "");
  section = section.replace(/\[\$([^\]-]*)(?:-[0-9A-Fa-f]+)?\]/g, (_m, sym: string) => (sym ? `"${sym}"` : ""));
  section = section.replace(/\[[<>=][^\]]*\]/g, "");

  try {
    if (isDateFormat(section)) return formatDate(number, section);
    return formatNumber(number, section, value < 0 && sections[1] === undefined);
  } catch {
    return formatGeneral(value);
  }
}

function splitSections(code: string): string[] {
  const sections: string[] = [];
  let current = "";
  let quoted = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '"') quoted = !quoted;
    if (ch === "\\" && i + 1 < code.length) {
      current += ch + code[++i];
      continue;
    }
    if (ch === ";" && !quoted) {
      sections.push(current);
      current = "";
      continue;
    }
    current += ch;
  }
  sections.push(current);
  return sections;
}

function formatGeneral(value: number): string {
  if (Number.isInteger(value) && Math.abs(value) < 1e15) return String(value);
  if (Math.abs(value) >= 1e11 || (Math.abs(value) < 1e-9 && value !== 0)) {
    return value.toExponential(5).replace(/\.?0+e/, "e").toUpperCase();
  }
  return String(Number(value.toPrecision(11)));
}

function applyText(section: string, text: string): string {
  return renderLiterals(section.replace(/@/g, "\u0000")).replace(/\u0000/g, text);
}

/** Converts quoted strings, escapes and padding codes to literal text. */
function renderLiterals(section: string): string {
  return section
    .replace(/"([^"]*)"/g, (_m, s: string) => s)
    .replace(/\\(.)/g, "$1")
    .replace(/_./g, " ")
    .replace(/\*./g, "");
}

function formatNumber(value: number, section: string, addMinus: boolean): string {
  // Separate literal prefix/suffix around the numeric placeholder block.
  const tokens: Array<{ literal: string } | { pattern: string }> = [];
  let i = 0;
  let literal = "";
  const flushLiteral = () => {
    if (literal) tokens.push({ literal });
    literal = "";
  };
  while (i < section.length) {
    const ch = section[i];
    if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      literal += section.slice(i + 1, end < 0 ? undefined : end);
      i = end < 0 ? section.length : end + 1;
      continue;
    }
    if (ch === "\\") {
      literal += section[i + 1] ?? "";
      i += 2;
      continue;
    }
    if (ch === "_") {
      literal += " ";
      i += 2;
      continue;
    }
    if (ch === "*") {
      i += 2;
      continue;
    }
    if ("0#?.,".includes(ch) || (ch === "E" && /E[+-]/.test(section.slice(i, i + 2)))) {
      // Collect a contiguous numeric pattern.
      flushLiteral();
      let j = i;
      while (j < section.length && /[0#?.,E+\-]/.test(section[j])) {
        if ((section[j] === "+" || section[j] === "-") && section[j - 1] !== "E") break;
        j++;
      }
      tokens.push({ pattern: section.slice(i, j) });
      i = j;
      continue;
    }
    literal += ch;
    i++;
  }
  flushLiteral();

  const percentCount = (section.replace(/"[^"]*"/g, "").match(/%/g) ?? []).length;
  let number = value * 100 ** percentCount;

  const numericPattern = tokens.find((t): t is { pattern: string } => "pattern" in t)?.pattern ?? "";
  let rendered: string;
  if (/E[+-]/.test(numericPattern)) {
    const [mantissa] = numericPattern.split("E");
    const decimals = (mantissa.split(".")[1] ?? "").length;
    rendered = Math.abs(number).toExponential(decimals).toUpperCase().replace(/E([+-])(\d)$/, "E$10$2");
  } else {
    // Trailing commas scale by 1000.
    let core = numericPattern;
    while (core.endsWith(",")) {
      number /= 1000;
      core = core.slice(0, -1);
    }
    const [intPattern, decPattern = ""] = core.split(".");
    const decimals = decPattern.replace(/[^0#?]/g, "").length;
    const minDecimals = decPattern.replace(/[^0]/g, "").length;
    let fixed = Math.abs(number).toFixed(decimals);
    if (decimals > minDecimals) {
      const [ip, dp = ""] = fixed.split(".");
      let trimmed = dp;
      while (trimmed.length > minDecimals && trimmed.endsWith("0")) trimmed = trimmed.slice(0, -1);
      fixed = trimmed ? `${ip}.${trimmed}` : ip;
    }
    const [rawInt, decPart] = fixed.split(".");
    let intPart = rawInt;
    const minInt = intPattern.replace(/[^0]/g, "").length;
    if (intPart === "0" && minInt === 0) intPart = "";
    intPart = intPart.padStart(minInt, "0");
    if (intPattern.includes(",")) {
      intPart = intPattern.includes(",##,") ? groupIndian(intPart) : intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
    }
    rendered = decPart !== undefined ? `${intPart}.${decPart}` : intPart;
    if (!rendered) rendered = "0";
  }

  let output = "";
  let placed = false;
  for (const token of tokens) {
    if ("literal" in token) {
      output += token.literal;
    } else if (!placed) {
      output += rendered;
      placed = true;
    }
  }
  if (!placed) output += rendered;
  output = output.replace(/\s+$/, (m) => (m.length > 1 ? " " : m));
  const isZeroDisplay = !/[1-9]/.test(rendered);
  return addMinus && !isZeroDisplay ? `-${output}` : output;
}

function groupIndian(digits: string): string {
  if (digits.length <= 3) return digits;
  const last3 = digits.slice(-3);
  const rest = digits.slice(0, -3).replace(/\B(?=(\d{2})+(?!\d))/g, ",");
  return `${rest},${last3}`;
}

function formatDate(serial: number, section: string): string {
  const date = serialToDate(serial);
  const y = date.getUTCFullYear();
  const mo = date.getUTCMonth();
  const d = date.getUTCDate();
  const wd = date.getUTCDay();
  let h = date.getUTCHours();
  const mi = date.getUTCMinutes();
  const s = date.getUTCSeconds();
  const ampm = /AM\/PM|A\/P/i.test(section);
  const isPm = h >= 12;
  if (ampm) h = h % 12 || 12;

  const tokens = section.match(/"[^"]*"|\\.|yyyy|yy|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM\/PM|am\/pm|A\/P|a\/p|./gi) ?? [];
  let output = "";
  let lastWasHour = false;
  for (let index = 0; index < tokens.length; index++) {
    const token = tokens[index];
    const lower = token.toLowerCase();
    const nextTimeToken = tokens.slice(index + 1).find((t) => /^[a-z]/i.test(t))?.toLowerCase();
    if (token.startsWith('"')) output += token.slice(1, -1);
    else if (token.startsWith("\\")) output += token.slice(1);
    else if (lower === "yyyy") output += String(y);
    else if (lower === "yy") output += String(y).slice(-2);
    else if (lower === "mmmmm") output += MONTHS[mo][0];
    else if (lower === "mmmm") output += MONTHS[mo];
    else if (lower === "mmm") output += MONTHS[mo].slice(0, 3);
    else if (lower === "mm" || lower === "m") {
      const isMinute = lastWasHour || nextTimeToken === "ss" || nextTimeToken === "s";
      const n = isMinute ? mi : mo + 1;
      output += lower === "mm" ? String(n).padStart(2, "0") : String(n);
    } else if (lower === "dddd") output += DAYS[wd];
    else if (lower === "ddd") output += DAYS[wd].slice(0, 3);
    else if (lower === "dd") output += String(d).padStart(2, "0");
    else if (lower === "d") output += String(d);
    else if (lower === "hh") output += String(h).padStart(2, "0");
    else if (lower === "h") output += String(h);
    else if (lower === "ss") output += String(s).padStart(2, "0");
    else if (lower === "s") output += String(s);
    else if (lower === "am/pm") output += isPm ? "PM" : "AM";
    else if (lower === "a/p") output += isPm ? "P" : "A";
    else output += token;
    if (/^h/.test(lower)) lastWasHour = true;
    else if (/^[a-z]/.test(lower)) lastWasHour = false;
  }
  return output;
}

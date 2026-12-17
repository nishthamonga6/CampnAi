import type { Db } from "mongodb";
import type { Cell, Sheet, Workbook } from "./workbook/types.ts";

/**
 * A readable record of who changed what in the team sheets, kept in the
 * MongoDB collection `activity_log` (newest first by `at`). Written after the
 * response is sent, so it never slows saving down.
 */
export type ActivityEntry = {
  at: Date;
  /** The signed-in email that made the change. */
  who: string;
  action:
    | "edited sheet"
    | "added sheet"
    | "deleted sheet"
    | "added file"
    | "deleted file"
    | "went live"
    | "updated live copy";
  /** One line you can read in MongoDB Atlas, e.g. `asha@campnai.com edited "Budget": B2 5000 → 7250`. */
  summary: string;
  sheet?: string;
  file?: string;
  /** How many cells changed (values, formulas or formatting). */
  cellsChanged?: number;
  /** Up to 25 value changes, before and after. */
  changes?: Array<{ cell: string; before: string; after: string }>;
  sheetId?: string;
  fileId?: string;
};

export const ACTIVITY_COLLECTION = "activity_log";
const MAX_CHANGES = 25;

function shown(cell: Cell | undefined) {
  if (!cell) return "";
  if (cell.f) return cell.f;
  return cell.v === undefined || cell.v === null ? "" : String(cell.v);
}

function quote(text: string) {
  if (text === "") return "(empty)";
  return text.length > 40 ? `${text.slice(0, 37)}…` : text;
}

function describeChanges(changes: ActivityEntry["changes"] = [], cellsChanged: number) {
  if (!changes.length) return cellsChanged ? `formatting of ${cellsChanged} cell${cellsChanged === 1 ? "" : "s"}` : "layout";
  const listed = changes.slice(0, 3).map((change) => `${change.cell} ${quote(change.before)} → ${quote(change.after)}`);
  const more = cellsChanged - listed.length;
  return `${listed.join(", ")}${more > 0 ? ` (+${more} more cell${more === 1 ? "" : "s"})` : ""}`;
}

function diffSheet(before: Sheet, after: Sheet) {
  const changes: NonNullable<ActivityEntry["changes"]> = [];
  let cellsChanged = 0;
  for (const address of new Set([...Object.keys(before.cells), ...Object.keys(after.cells)])) {
    const was = before.cells[address];
    const now = after.cells[address];
    const valueChanged = shown(was) !== shown(now);
    if (!valueChanged && JSON.stringify(was?.s ?? null) === JSON.stringify(now?.s ?? null)) continue;
    cellsChanged += 1;
    if (valueChanged && changes.length < MAX_CHANGES) changes.push({ cell: address, before: shown(was), after: shown(now) });
  }
  return { changes, cellsChanged };
}

/** The log entries for one save: added, deleted and edited sheets, with the cells that changed. */
export function workbookActivity(previous: Workbook | null, next: Workbook, who: string, at: Date): ActivityEntry[] {
  const entries: ActivityEntry[] = [];
  const earlier = new Map((previous?.sheets ?? []).map((sheet) => [sheet.id, sheet]));
  for (const sheet of next.sheets) {
    const before = earlier.get(sheet.id);
    earlier.delete(sheet.id);
    if (!before) {
      const cells = Object.keys(sheet.cells).length;
      entries.push({
        at, who, action: "added sheet", sheet: sheet.name, sheetId: sheet.id, cellsChanged: cells,
        summary: `${who} added sheet "${sheet.name}" (${cells} cell${cells === 1 ? "" : "s"})`,
      });
      continue;
    }
    if (JSON.stringify(before) === JSON.stringify(sheet)) continue;
    const { changes, cellsChanged } = diffSheet(before, sheet);
    const renamed = before.name !== sheet.name ? ` (renamed from "${before.name}")` : "";
    entries.push({
      at, who, action: "edited sheet", sheet: sheet.name, sheetId: sheet.id, cellsChanged, changes,
      summary: `${who} edited "${sheet.name}"${renamed}: ${describeChanges(changes, cellsChanged)}`,
    });
  }
  for (const sheet of earlier.values()) {
    entries.push({ at, who, action: "deleted sheet", sheet: sheet.name, sheetId: sheet.id, summary: `${who} deleted sheet "${sheet.name}"` });
  }
  return entries;
}

let indexReady: Promise<unknown> | null = null;

/** Saves entries to `activity_log`. Never throws: a logging problem must not break saving. */
export async function recordActivity(db: Db, entries: ActivityEntry[]) {
  if (!entries.length) return;
  try {
    const collection = db.collection<ActivityEntry>(ACTIVITY_COLLECTION);
    indexReady ??= collection.createIndex({ at: -1 }).catch(() => (indexReady = null));
    await collection.insertMany(entries, { ordered: false });
  } catch (error) {
    console.error("activity_log: could not record", error instanceof Error ? error.message : error);
  }
}

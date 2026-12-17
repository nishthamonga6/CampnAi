import { createHash } from "node:crypto";
import { isTeamAccount } from "./account-auth.ts";
import type { Sheet } from "./workbook/types.ts";

/**
 * Who last changed each sheet, worked out on the server by comparing each
 * saved sheet with the previous save, so it can't be spoofed and saving an
 * unchanged sheet never changes its editor.
 */
export type SheetEdit = {
  id: string;
  hash: string;
  /** Unknown for sheets that existed before edits were tracked. */
  by?: string;
  at?: string;
};

export function sheetHash(sheet: Sheet) {
  return createHash("sha1").update(JSON.stringify(sheet)).digest("base64url");
}

/** Edits before tracking began: every sheet as it is, with no editor. */
export function baselineSheetEdits(sheets: Sheet[]): SheetEdit[] {
  return sheets.map((sheet) => ({ id: sheet.id, hash: sheetHash(sheet) }));
}

/** The edits after `email` saves `sheets`: changed or new sheets are theirs, the rest keep their editor. */
export function nextSheetEdits(previous: SheetEdit[], sheets: Sheet[], email: string, at: string): SheetEdit[] {
  const known = new Map(previous.map((edit) => [edit.id, edit]));
  return sheets.map((sheet) => {
    const hash = sheetHash(sheet);
    const before = known.get(sheet.id);
    return before && before.hash === hash ? before : { id: sheet.id, hash, by: email, at };
  });
}

/** What the browser needs: sheet id → who and when, for sheets with a known editor. */
export function publicSheetEdits(edits: SheetEdit[] | undefined) {
  const result: Record<string, { by: string; at: string; team?: true }> = {};
  for (const edit of edits ?? []) {
    if (edit.by && edit.at) result[edit.id] = { by: edit.by, at: edit.at, ...(isTeamAccount(edit.by) ? { team: true as const } : {}) };
  }
  return result;
}

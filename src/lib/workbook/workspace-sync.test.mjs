import assert from "node:assert/strict";
import test from "node:test";
import { createSheet, createWorkbook } from "./model.ts";
import {
  applySharedSheetUpdates,
  canonicalizeSharedSheetNames,
  changedSharedSheetIds,
  conflictingSharedSheetIds,
  mergeSharedFileSheets,
  removeSharedFileSheets,
} from "./workspace-sync.ts";

function withSheets(...sheets) {
  const workbook = createWorkbook("book", "starter", "now");
  return { ...workbook, sheets, activeSheetId: sheets[0].id };
}

test("personal view combines shared file sheets without saving them as personal sheets", () => {
  const personal = withSheets(createSheet("private", "Private"));
  const shared = withSheets(createSheet("main-file", "Main file"), createSheet("main-only", "Other"));
  const view = mergeSharedFileSheets(personal, shared, new Set(["main-file"]));

  assert.deepEqual(view.sheets.map(({ id }) => id), ["private", "main-file"]);
  assert.deepEqual(removeSharedFileSheets(view, new Set(["main-file"])).sheets.map(({ id }) => id), ["private"]);
});

test("shared sheet updates preserve unrelated concurrent changes and detect same-sheet conflicts", () => {
  const baseFile = { ...createSheet("shared-file", "File"), cells: { A1: { v: "old" } } };
  const baseOther = createSheet("unrelated", "Unrelated");
  const baseline = withSheets(baseFile, baseOther);
  const draftFile = { ...baseFile, cells: { A1: { v: "personal edit" } } };
  const draft = withSheets(draftFile, baseOther);
  const latestOther = { ...baseOther, cells: { A1: { v: "other user's edit" } } };
  const latest = withSheets(baseFile, latestOther);
  const changedIds = changedSharedSheetIds(baseline, draft, new Set(["shared-file"]));

  assert.deepEqual(changedIds, ["shared-file"]);
  assert.deepEqual(conflictingSharedSheetIds(baseline, latest, draft, changedIds), []);
  const merged = applySharedSheetUpdates(latest, draft, changedIds);
  assert.equal(merged.sheets.find(({ id }) => id === "shared-file")?.cells.A1.v, "personal edit");
  assert.equal(merged.sheets.find(({ id }) => id === "unrelated")?.cells.A1.v, "other user's edit");

  const conflicting = withSheets(
    { ...baseFile, cells: { A1: { v: "main edit" } } },
    latestOther,
  );
  assert.deepEqual(conflictingSharedSheetIds(baseline, conflicting, draft, changedIds), ["shared-file"]);
});

test("unchanged shared sheets from a browser backup are not treated as edits", () => {
  const sharedSheet = { ...createSheet("shared-file", "File"), cells: { A1: { v: "same" } } };
  const baseline = withSheets(sharedSheet);
  const browserCopy = withSheets({ ...sharedSheet, cells: { ...sharedSheet.cells } });

  assert.notEqual(baseline.sheets[0], browserCopy.sheets[0]);
  assert.deepEqual(changedSharedSheetIds(baseline, browserCopy, new Set(["shared-file"])), []);
});

test("duplicate names in personal views are labeled without renaming the shared sheet", () => {
  const personal = withSheets(createSheet("private", "Data"));
  const sharedSheet = createSheet("shared-file", "Data");
  const shared = withSheets(sharedSheet);
  const view = mergeSharedFileSheets(personal, shared, new Set(["shared-file"]));
  const sharedViewSheet = view.sheets.find(({ id }) => id === "shared-file");
  const names = new Map([["shared-file", sharedViewSheet.name]]);

  assert.equal(sharedViewSheet.name, "Data (Main)");
  assert.deepEqual(
    changedSharedSheetIds(shared, canonicalizeSharedSheetNames(view, shared, names), new Set(["shared-file"])),
    [],
  );
  const edited = {
    ...view,
    sheets: view.sheets.map((sheet) => sheet.id === "shared-file" ? { ...sheet, cells: { A1: { v: 42 } } } : sheet),
  };
  const normalized = canonicalizeSharedSheetNames(edited, shared, names);
  assert.equal(normalized.sheets.find(({ id }) => id === "shared-file").name, "Data");
  assert.deepEqual(changedSharedSheetIds(shared, normalized, new Set(["shared-file"])), ["shared-file"]);
});

test("removing the only shared sheet leaves an editable personal sheet", () => {
  const shared = withSheets(createSheet("shared-file", "File"));
  const personalView = mergeSharedFileSheets(withSheets(createSheet("private", "Sheet1")), shared, new Set(["shared-file"]));
  const afterDelete = removeSharedFileSheets(personalView, new Set(["shared-file"]));

  assert.equal(afterDelete.sheets.length, 1);
  assert.notEqual(afterDelete.sheets[0].id, "shared-file");
  assert.equal(afterDelete.activeSheetId, afterDelete.sheets[0].id);
});

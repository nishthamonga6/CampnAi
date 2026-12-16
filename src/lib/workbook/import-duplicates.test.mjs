import assert from "node:assert/strict";
import test from "node:test";
import { createWorkbook } from "./model.ts";
import { csvToSheet } from "./xlsx-io.ts";
import { findImportDuplicates } from "./import-duplicates.ts";

function sheet(name, rows, id = name) {
  const result = csvToSheet(name, rows);
  result.id = id;
  return result;
}

function workbook(sheets) {
  const base = createWorkbook("workbook", "starter", "2026-12-16T00:00:00.000Z");
  return {
    ...base,
    sheets,
    activeSheetId: sheets[0]?.id ?? "starter",
  };
}

test("duplicate names, sheet contents, file contents, and data rows are reported", () => {
  const current = workbook([
    sheet("Clients", [["Name", "Status"], ["Asha", "Active"]], "current"),
  ]);
  const imports = [{
    fileName: "clients.csv",
    contentHash: "same-file",
    sheets: [sheet("Clients", [["Name", "Status"], ["Asha", "Active"]], "incoming")],
  }];
  const existingFiles = [{
    id: "file-1",
    name: "original.csv",
    kind: "csv",
    sizeBytes: 100,
    sheetIds: ["current"],
    uploadedAt: "2026-12-15T00:00:00.000Z",
    contentHash: "same-file",
  }];

  assert.deepEqual(findImportDuplicates(current, imports, existingFiles), [
    '"clients.csv" has already been imported with identical file contents.',
    'A sheet named "Clients" already exists.',
    '"Clients" has the same cell data as "Clients".',
    '"Clients" contains 1 duplicate data row already present in the workbook or this import.',
  ]);
});

test("duplicate rows within a new sheet are detected without flagging a distinct sheet", () => {
  const current = workbook([sheet("Clients", [["Name", "Status"], ["Asha", "Active"]], "current")]);
  const imports = [{
    fileName: "new.csv",
    contentHash: "new-file",
    sheets: [sheet("Prospects", [["Name", "Status"], ["Mina", "New"], ["Mina", "New"]], "incoming")],
  }];

  assert.deepEqual(findImportDuplicates(current, imports, []), [
    '"Prospects" contains 1 duplicate data row already present in the workbook or this import.',
  ]);
});

test("an empty starter sheet does not trigger a duplicate-name warning", () => {
  const current = createWorkbook("workbook", "starter", "2026-12-16T00:00:00.000Z");
  const imports = [{
    fileName: "sheet.csv",
    contentHash: "new-file",
    sheets: [sheet("Sheet1", [["Name"], ["Asha"]], "incoming")],
  }];

  assert.deepEqual(findImportDuplicates(current, imports, []), []);
});

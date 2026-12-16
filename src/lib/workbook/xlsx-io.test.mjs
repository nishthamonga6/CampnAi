import assert from "node:assert/strict";
import test from "node:test";
import {
  bandingFillFor,
  conditionToExpression,
  csvToSheet,
  emptySheet,
  expressionToCondition,
  exportSheetToCsv,
  exportWorkbookToCsvZip,
  exportWorkbookToXlsx,
  importXlsx,
} from "./xlsx-io.ts";
import { parseRange } from "./address.ts";
import JSZip from "jszip";

function workbookWith(sheets) {
  return {
    version: 1,
    id: "wb",
    name: "Test",
    sheets,
    activeSheetId: sheets[0].id,
    templates: [],
    defaultTemplateId: null,
    updatedAt: new Date().toISOString(),
  };
}

function sampleSheet() {
  const sheet = emptySheet("Clients", "s1");
  sheet.cells = {
    A1: { v: "Name", s: { bold: true, fill: "#1F4E79", color: "#FFFFFF" } },
    B1: { v: "Amount", s: { bold: true } },
    C1: { v: "Status" },
    D1: { v: "Joined" },
    A2: { v: "Acme" },
    B2: { v: 1200.5, s: { numFmt: "$#,##0.00" } },
    C2: { v: "Pending" },
    D2: { v: 45000, s: { numFmt: "dd-mmm-yyyy" } },
    A3: { v: "Beta" },
    B3: { v: 300 },
    C3: { v: "Done" },
    B4: { f: "=SUM(B2:B3)", v: 1500.5, s: { italic: true, borderTop: { style: "thin", color: "#000000" } } },
    A5: { v: "Merged title" },
  };
  sheet.merges = ["A5:C5"];
  sheet.freeze = { rows: 1, cols: 1 };
  sheet.colWidths = { 0: 140, 1: 98 };
  sheet.rowHeights = { 0: 32 };
  sheet.validations = [
    { id: "v1", range: "C2:C50", type: "list", values: ["Pending", "Done"], strict: true },
    { id: "v2", range: "B2:B50", type: "decimal", min: 0, max: 100000, strict: false },
  ];
  sheet.conditionalFormats = [
    {
      id: "c1",
      range: "A2:D50",
      condition: { kind: "equals", value: "Pending" },
      testColumn: "C",
      style: { fill: "#FFF2CC" },
    },
  ];
  return sheet;
}

test("xlsx round trip keeps values, formulas, styles, layout, validations, and rules", async () => {
  const sheet = sampleSheet();
  const buffer = await exportWorkbookToXlsx(workbookWith([sheet]), (sheetId, row, col) =>
    sheetId === "s1" && row === 3 && col === 1 ? 1500.5 : null,
  );
  assert.ok(buffer instanceof ArrayBuffer);
  assert.ok(buffer.byteLength > 0);

  const [imported] = await importXlsx(buffer);
  assert.equal(imported.name, "Clients");
  assert.equal(imported.cells.A1.v, "Name");
  assert.equal(imported.cells.A1.s.bold, true);
  assert.equal(imported.cells.A1.s.fill, "#1F4E79");
  assert.equal(imported.cells.A1.s.color, "#FFFFFF");
  assert.equal(imported.cells.B2.v, 1200.5);
  assert.equal(imported.cells.B2.s.numFmt, "$#,##0.00");
  assert.equal(imported.cells.D2.s.numFmt, "dd-mmm-yyyy");
  assert.equal(imported.cells.B4.f, "=SUM(B2:B3)");
  assert.equal(imported.cells.B4.v, 1500.5);
  assert.equal(imported.cells.B4.s.italic, true);
  assert.deepEqual(imported.cells.B4.s.borderTop, { style: "thin", color: "#000000" });
  assert.deepEqual(imported.merges, ["A5:C5"]);
  assert.deepEqual(imported.freeze, { rows: 1, cols: 1 });
  assert.ok(Math.abs(imported.colWidths[0] - 140) <= 2);
  assert.ok(Math.abs(imported.rowHeights[0] - 32) <= 2);

  const list = imported.validations.find((v) => v.type === "list");
  assert.deepEqual(list.values, ["Pending", "Done"]);
  assert.equal(list.range, "C2:C50");
  assert.equal(list.strict, true);
  const decimal = imported.validations.find((v) => v.type === "decimal");
  assert.equal(decimal.min, 0);
  assert.equal(decimal.max, 100000);
  assert.equal(decimal.strict, false);

  assert.equal(imported.conditionalFormats.length, 1);
  const rule = imported.conditionalFormats[0];
  assert.equal(rule.range, "A2:D50");
  assert.deepEqual(rule.condition, { kind: "equals", value: "Pending" });
  assert.equal(rule.testColumn, "C");
  assert.equal(rule.style.fill, "#FFF2CC");
});

test("column styles and banding are materialized on export", async () => {
  const sheet = emptySheet("Banded", "s2");
  sheet.cells = { A1: { v: "H" }, A2: { v: 1 }, A3: { v: 2 }, B3: { v: "x", s: { fill: "#FF0000" } } };
  sheet.columnStyles = { B: { numFmt: "0.0%" } };
  sheet.banding = { headerRow: 1, firstColumn: "A", lastColumn: "B", oddFill: "#EEEEEE", evenFill: "#FFFFFF" };
  assert.equal(bandingFillFor(sheet, 1, 0), "#EEEEEE");
  assert.equal(bandingFillFor(sheet, 2, 0), "#FFFFFF");
  assert.equal(bandingFillFor(sheet, 0, 0), undefined);

  const [imported] = await importXlsx(await exportWorkbookToXlsx(workbookWith([sheet])));
  assert.equal(imported.cells.A2.s.fill, "#EEEEEE");
  assert.equal(imported.cells.B3.s.fill, "#FF0000", "explicit fill wins over banding");
  assert.equal(imported.cells.B2.s.numFmt, "0.0%");
});

test("workbook CSV ZIP exports every sheet with distinct safe filenames", async () => {
  const first = emptySheet("Sales/West", "s1");
  first.cells = { A1: { v: "Region" }, A2: { v: "West" } };
  const second = emptySheet("Sales:West", "s2");
  second.cells = { A1: { v: "Region" }, A2: { v: "East" } };

  const buffer = await exportWorkbookToCsvZip(workbookWith([first, second]));
  const zip = await JSZip.loadAsync(buffer);

  assert.deepEqual(Object.keys(zip.files).sort(), ["Sales-West (2).csv", "Sales-West.csv"]);
  assert.equal(await zip.file("Sales-West.csv").async("string"), "\uFEFFRegion\r\nWest");
  assert.equal(await zip.file("Sales-West (2).csv").async("string"), "\uFEFFRegion\r\nEast");
});

test("conditional format expressions round trip for every supported kind", () => {
  const range = parseRange("A2:C20");
  const cases = [
    [{ kind: "notEquals", value: 5 }, undefined],
    [{ kind: "contains", value: 'say "hi"' }, "B"],
    [{ kind: "notContains", value: "x" }, undefined],
    [{ kind: "startsWith", value: "VIP" }, "A"],
    [{ kind: "greaterThan", value: 10 }, undefined],
    [{ kind: "lessThanOrEqual", value: -2.5 }, "C"],
    [{ kind: "between", value: 1, value2: 9 }, undefined],
    [{ kind: "blank" }, "B"],
    [{ kind: "notBlank" }, undefined],
    [{ kind: "duplicate" }, "A"],
    [{ kind: "unique" }, undefined],
    [{ kind: "top", count: 3 }, undefined],
    [{ kind: "bottom", count: 2 }, "C"],
    [{ kind: "aboveAverage" }, undefined],
    [{ kind: "belowAverage" }, "B"],
  ];
  for (const [condition, testColumn] of cases) {
    const expression = conditionToExpression({ id: "x", range: "A2:C20", condition, testColumn, style: {} }, range);
    const parsed = expressionToCondition(expression);
    assert.deepEqual(parsed.condition, condition, expression);
    assert.equal(parsed.testColumn, testColumn, expression);
  }
  assert.deepEqual(expressionToCondition("=MOD(ROW(),2)=0").condition, {
    kind: "formula",
    formula: "=MOD(ROW(),2)=0",
  });
});

test("csvToSheet converts plain numbers but keeps ids, phones, and headers as text", () => {
  const sheet = csvToSheet("Data", [
    ["Name", "123", "Phone", "Zip"],
    ["Acme", "1200", "+1 555 0100", "02134"],
    ["Beta", "-3.5", "5550100", ""],
  ]);
  assert.equal(sheet.cells.B1.v, "123");
  assert.equal(sheet.cells.B2.v, 1200);
  assert.equal(sheet.cells.B3.v, -3.5);
  assert.equal(sheet.cells.C2.v, "+1 555 0100");
  assert.equal(sheet.cells.C3.v, 5550100);
  assert.equal(sheet.cells.D2.v, "02134");
  assert.equal(sheet.cells.D3, undefined);
  assert.ok(sheet.rowCount >= 50);
  assert.ok(sheet.colCount >= 12);
});

test("exportSheetToCsv quotes values, uses formula results, and trims empty edges", () => {
  const sheet = emptySheet("Out", "s3");
  sheet.cells = {
    A1: { v: "Name" },
    B1: { v: "Note" },
    A2: { v: "Acme, Inc." },
    B2: { v: 'He said "hi"' },
    A3: { f: "=1+1", v: 0 },
    B3: { v: true },
    C9: { s: { bold: true } },
  };
  const csv = exportSheetToCsv(sheet, (_id, row, col) => (row === 2 && col === 0 ? 2 : null));
  assert.equal(csv, 'Name,Note\r\n"Acme, Inc.","He said ""hi"""\r\n2,TRUE');
  assert.equal(exportSheetToCsv(emptySheet("Empty")), "");
});

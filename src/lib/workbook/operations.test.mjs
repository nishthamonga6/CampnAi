import assert from "node:assert/strict";
import test from "node:test";
import { runOperation, OperationError } from "./operations.ts";
import { buildSheetView } from "./display.ts";
import { createWorkbook, findSheet, getCell } from "./model.ts";
import { csvToSheet } from "./xlsx-io.ts";

function ctx() {
  let n = 0;
  return { newId: () => `id-${++n}`, now: "2026-12-15T00:00:00.000Z", reference: null };
}

function sampleWorkbook() {
  const wb = createWorkbook("wb", "s0", "2026-12-15T00:00:00.000Z");
  const sheet = csvToSheet("Clients", [
    ["Client", "Status", "Phone", "Amount", "Due"],
    ["Acme", "Pending", "9876543210", "1200", "2026-01-05"],
    ["Bolt", "Completed", "+91 98765 43211", "800", "2026-02-10"],
    ["Acme", "Pending", "9876543210", "1200", "2026-01-05"],
    ["Cora", "Completed", "(555) 123 4567", "300", "2026-03-01"],
  ]);
  sheet.id = "clients";
  return { ...wb, sheets: [sheet], activeSheetId: "clients" };
}

function run(wb, tool, input, c = ctx()) {
  return runOperation(wb, tool, input, c);
}

test("format_headers styles and freezes the header row", () => {
  const { workbook } = run(sampleWorkbook(), "format_headers", { sheet: "Clients" });
  const sheet = findSheet(workbook, "Clients");
  assert.equal(getCell(sheet, 0, 0).s.bold, true);
  assert.equal(getCell(sheet, 0, 4).s.fill, "#1F4E79");
  assert.deepEqual(sheet.freeze, { rows: 1, cols: 0 });
});

test("row highlight rule shows on matching rows only", () => {
  const out = run(sampleWorkbook(), "apply_conditional_formatting", {
    range: "A2:E5",
    test_column: "Status",
    condition: { kind: "equals", value: "pending" },
    style: { fill: "#FFF2CC" },
  });
  const sheet = findSheet(out.workbook, "Clients");
  const view = buildSheetView(out.workbook, sheet);
  assert.equal(view.display(1, 0).style?.fill, "#FFF2CC");
  assert.equal(view.display(2, 0).style?.fill, undefined);
});

test("currency and date formats convert text and render", () => {
  let wb = sampleWorkbook();
  wb = run(wb, "format_cells", { range: "D:D", style: { numFmt: "currency" } }).workbook;
  wb = run(wb, "format_cells", { range: "E2:E5", style: { numFmt: "date_short" } }).workbook;
  const sheet = findSheet(wb, "Clients");
  const view = buildSheetView(wb, sheet);
  assert.equal(view.display(1, 3).text, "$1,200.00");
  assert.equal(view.display(1, 4).text, "05-Jan-2026");
});

test("apply_formula fills down and computes; insert_rows keeps formulas pointing at data", () => {
  let wb = sampleWorkbook();
  wb = run(wb, "apply_formula", { range: "F2:F5", formula: "=D2*2" }).workbook;
  let sheet = findSheet(wb, "Clients");
  assert.equal(getCell(sheet, 2, 5).f, "=D3*2");
  assert.equal(buildSheetView(wb, sheet).value(4, 5), 600);
  wb = run(wb, "insert_rows", { before_row: 3, count: 1 }).workbook;
  sheet = findSheet(wb, "Clients");
  assert.equal(getCell(sheet, 3, 5).f, "=D4*2");
  assert.equal(buildSheetView(wb, sheet).value(3, 5), 1600);
});

test("apply_formula refuses to overwrite values without permission", () => {
  assert.throws(() => run(sampleWorkbook(), "apply_formula", { range: "D2:D3", formula: "=1" }), OperationError);
});

test("sort_range orders rows descending by amount", () => {
  const { workbook } = run(sampleWorkbook(), "sort_range", { keys: [{ column: "Amount", order: "desc" }] });
  const sheet = findSheet(workbook, "Clients");
  assert.deepEqual([1, 2, 3, 4].map((r) => getCell(sheet, r, 3).v), [1200, 1200, 800, 300]);
});

test("clean_data removes duplicates and formats phones", () => {
  const { workbook } = run(sampleWorkbook(), "clean_data", {
    operations: [{ type: "remove_duplicate_rows" }, { type: "phone", columns: ["Phone"], pattern: "XXX-XXX-XXXX" }],
  });
  const sheet = findSheet(workbook, "Clients");
  assert.equal(getCell(sheet, 4, 0), undefined);
  assert.equal(getCell(sheet, 1, 2).v, "987-654-3210");
  assert.equal(getCell(sheet, 3, 2).v, "555-123-4567");
});

test("create_summary_table builds live formulas with totals", () => {
  const { workbook, focusSheetId } = run(sampleWorkbook(), "create_summary_table", {
    group_by: "Status",
    aggregates: [{ column: "Amount", function: "sum" }, { function: "count" }],
  });
  const sheet = workbook.sheets.find((s) => s.id === focusSheetId);
  const view = buildSheetView(workbook, sheet);
  assert.equal(view.value(1, 0), "Completed");
  assert.equal(view.value(1, 1), 1100);
  assert.equal(view.value(2, 1), 2400);
  assert.equal(view.value(3, 1), 3500);
  assert.equal(view.value(3, 2), 4);
});

test("apply_template copies header style, widths, banding and rules by column name", () => {
  let wb = sampleWorkbook();
  wb = run(wb, "format_headers", {}).workbook;
  wb = run(wb, "resize_columns", { columns: "A", width: 200 }).workbook;
  wb = run(wb, "apply_cell_style", { range: "A1:E5", preset: "alternating_rows" }).workbook;
  wb = run(wb, "apply_conditional_formatting", { range: "A2:E5", test_column: "Status", condition: { kind: "equals", value: "Pending" }, style: { fill: "#FFEB9C" } }).workbook;
  const other = csvToSheet("New", [["Amount", "Client", "Status"], ["50", "Zed", "Pending"]]);
  other.id = "new";
  wb = { ...wb, sheets: [...wb.sheets, other] };
  const out = run(wb, "apply_template", { target_sheet: "New", template: "Clients", rearrange_columns: true });
  const sheet = findSheet(out.workbook, "New");
  assert.equal(getCell(sheet, 0, 0).v, "Client");
  assert.equal(getCell(sheet, 1, 0).v, "Zed");
  assert.equal(getCell(sheet, 0, 0).s.fill, "#1F4E79");
  assert.equal(sheet.colWidths["0"], 200);
  assert.ok(sheet.banding);
  const view = buildSheetView(out.workbook, sheet);
  assert.equal(view.display(1, 0).style?.fill, "#FFEB9C");
});

test("merge refuses to discard values and replay with recorded ids is deterministic", () => {
  assert.throws(() => run(sampleWorkbook(), "merge_cells", { range: "A2:B2" }), /discard_other_values/);
  const ids = [];
  const recording = { newId: () => { const id = `r-${ids.length}`; ids.push(id); return id; }, now: "t" };
  const first = runOperation(sampleWorkbook(), "apply_data_validation", { range: "B2:B5", type: "list", values: ["Pending", "Completed"] }, recording);
  const queue = [...ids];
  const replay = runOperation(sampleWorkbook(), "apply_data_validation", { range: "B2:B5", type: "list", values: ["Pending", "Completed"] }, { newId: () => queue.shift(), now: "t" });
  assert.deepEqual(replay.workbook, first.workbook);
});

test("rename_sheet updates formulas on other sheets", () => {
  let wb = sampleWorkbook();
  wb = run(wb, "create_sheet", { name: "Totals", rows: [["=SUM(Clients!D2:D5)"]] }).workbook;
  wb = run(wb, "rename_sheet", { sheet: "Clients", new_name: "Client List" }).workbook;
  const totals = findSheet(wb, "Totals");
  assert.equal(getCell(totals, 0, 0).f, "=SUM('Client List'!D2:D5)");
  assert.equal(buildSheetView(wb, totals).value(0, 0), 3500);
});

test("filter hides rows that do not match", () => {
  const { workbook } = run(sampleWorkbook(), "set_filter", { conditions: [{ column: "Status", values: ["Completed"] }] });
  const view = buildSheetView(workbook, findSheet(workbook, "Clients"));
  assert.deepEqual([...view.hiddenRows].sort(), [1, 3]);
});

test("browser replay of server-recorded operations reproduces the same workbook", async () => {
  const { runAndFocus, replayOperations } = await import("./operations.ts");
  const reference = csvToSheet("Ref", [["Client", "Status", "Amount"], ["X", "Pending", "5"]]);
  reference.cells.A1.s = { bold: true, fill: "#123456", color: "#FFFFFF" };
  reference.colWidths["0"] = 222;
  const steps = [
    ["format_headers", {}],
    ["apply_template", { template: "reference", rearrange_columns: true }],
    ["apply_data_validation", { range: "B2:B5", type: "list", values: ["Pending", "Completed"] }],
    ["create_summary_table", { group_by: "Status", aggregates: [{ column: "Amount", function: "sum" }] }],
    ["format_cells", { range: "B:B", style: { numFmt: "currency" } }],
  ];
  let server = sampleWorkbook();
  const recorded = [];
  const now = "2026-12-15T10:00:00.000Z";
  for (const [tool, input] of steps) {
    const ids = [];
    const out = runAndFocus(server, tool, input, { now, reference, newId: () => { const id = `u${Math.random()}`; ids.push(id); return id; } });
    server = out.workbook;
    recorded.push({ tool, input: out.recordedInput ?? input, ids, summary: out.summary, structural: out.structural, focusSheetId: out.focusSheetId });
  }
  const client = replayOperations(sampleWorkbook(), JSON.parse(JSON.stringify(recorded)), now);
  assert.deepEqual(client, server);
  assert.equal(findSheet(client, "Clients").colWidths["0"], 222);
});

test("summary table without a value column sums the column named in the label, not the group column", () => {
  const sheet = { ...csvToSheet("Clients", [["Client", "Status", "Amount"], ["A", "Pending", "100"], ["B", "Done", "50"], ["C", "Pending", "25"]]), id: "s1" };
  const base = { ...createWorkbook("wb", "s1", "2026-12-15T00:00:00.000Z"), sheets: [sheet], activeSheetId: "s1" };
  const out = runOperation(base, "create_summary_table", { source_sheet: "Clients", group_by: "Status", aggregates: [{ function: "sum", label: "Total Amount" }] }, ctx()).workbook;
  const summary = out.sheets.find((s) => s.name !== "Clients");
  const view = buildSheetView(out, summary);
  assert.equal(view.display(1, 0).text, "Done");
  assert.equal(view.display(1, 1).text, "50");
  assert.equal(view.display(2, 1).text, "125");
});

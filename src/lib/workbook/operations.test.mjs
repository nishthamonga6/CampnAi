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

function influencerWorkbook() {
  const wb = createWorkbook("wb", "s0", "2026-12-15T00:00:00.000Z");
  const a = csvToSheet("Perfume Reviewers", [
    ["Name", "Followers", "Tier", "Deliverable"],
    ["Asha", "12.5K", "Micro", "1 Reel"],
    ["Bina", "1.2M", "Macro", "1 Reel"],
    ["Chirag", "950", "Nano", "1 Non-Collab Reel"],
    ["", "", "", "1 Story"],
    ["Dev", "2 Lakh", "Macro", "1 Reel"],
    ["Esha", "", "Micro", "1 Reel"],
  ]);
  a.id = "perfume";
  a.merges = ["A4:A5", "B4:B5", "C4:C5"];
  const b = csvToSheet("Mom profiles", [["Name", "Followers"], ["Z", "5K"], ["Y", "50K"]]);
  b.id = "mom";
  return { ...wb, sheets: [a, b], activeSheetId: "perfume" };
}

test("sort_range reads K/M/Lakh amounts, keeps merged rows together and puts blanks last", () => {
  const { workbook } = run(influencerWorkbook(), "sort_range", { keys: [{ column: "Followers", order: "desc" }] });
  const sheet = findSheet(workbook, "Perfume Reviewers");
  const names = [1, 2, 3, 4, 5, 6].map((r) => getCell(sheet, r, 0)?.v ?? "");
  assert.deepEqual(names, ["Bina", "Dev", "Asha", "Chirag", "", "Esha"]);
  assert.equal(getCell(sheet, 5, 3).v, "1 Story");
  assert.deepEqual([...sheet.merges].sort(), ["A5:A6", "B5:B6", "C5:C6"]);
});

test("sort_range ascending moves merges with their block", () => {
  const { workbook } = run(influencerWorkbook(), "sort_range", { keys: [{ column: "Followers", order: "asc" }] });
  const sheet = findSheet(workbook, "Perfume Reviewers");
  assert.equal(getCell(sheet, 1, 0).v, "Chirag");
  assert.equal(getCell(sheet, 2, 3).v, "1 Story");
  assert.deepEqual([...sheet.merges].sort(), ["A2:A3", "B2:B3", "C2:C3"]);
});

test("sort_range supports a custom order and loose sheet names", () => {
  const { workbook } = run(influencerWorkbook(), "sort_range", {
    sheet: "perfume reviewers sheet",
    keys: [{ column: "Tier", custom_order: ["Nano", "Micro", "Macro"] }, { column: "Followers", order: "desc" }],
  });
  const sheet = findSheet(workbook, "Perfume Reviewers");
  assert.deepEqual([1, 3, 4, 5, 6].map((r) => getCell(sheet, r, 0).v), ["Chirag", "Asha", "Esha", "Bina", "Dev"]);
});

test("sort_range works on a non-active sheet", () => {
  const { workbook } = run(influencerWorkbook(), "sort_range", { sheet: "Mom profiles", keys: [{ column: "Followers", order: "desc" }] });
  const sheet = findSheet(workbook, "Mom profiles");
  assert.deepEqual([1, 2].map((r) => getCell(sheet, r, 0).v), ["Y", "Z"]);
});

test("sort_range refuses merges that cross the sorted area", () => {
  const wb = influencerWorkbook();
  wb.sheets[0].merges = ["A1:A2"];
  assert.throws(() => run(wb, "sort_range", { keys: [{ column: "Name" }] }), OperationError);
});

function sortedColumn(rows, column, order, col = 1) {
  const base = createWorkbook("wb", "s0", "2026-12-15T00:00:00.000Z");
  const sheet = csvToSheet("Data", rows, "s1");
  const { workbook } = runOperation({ ...base, sheets: [sheet], activeSheetId: sheet.id }, "sort_range", { keys: [{ column, order }] }, ctx());
  return rows.map((_row, index) => getCell(workbook.sheets[0], index, col)?.v ?? "");
}

test("sort_range puts N/A and - after numbers in both directions", () => {
  const rows = [["Name", "Followers"], ["A", "12K"], ["B", "N/A"], ["C", "1.2M"], ["D", "-"], ["E", "500"], ["F", ""]];
  const desc = sortedColumn(rows, "Followers", "desc");
  assert.deepEqual(desc.slice(1, 4), ["1.2M", "12K", 500]);
  assert.deepEqual(new Set(desc.slice(4, 6)), new Set(["N/A", "-"]));
  assert.equal(desc[6], "");
  const asc = sortedColumn(rows, "Followers", "asc");
  assert.deepEqual(asc.slice(1, 4), [500, "12K", "1.2M"]);
  assert.equal(asc[6], "");
});

test("sort_range reads DD/MM/YYYY dates day-first", () => {
  const rows = [["Name", "Date"], ["A", "05/03/2026"], ["B", "15/03/2026"], ["C", "01/04/2026"], ["D", "28/02/2026"]];
  assert.deepEqual(sortedColumn(rows, "Date", "asc").slice(1), ["28/02/2026", "05/03/2026", "15/03/2026", "01/04/2026"]);
});

test("sort_range reads short dates like 5-Mar-26 and Dec'25", () => {
  const rows = [["Name", "Date"], ["A", "5-Mar-26"], ["B", "15-Mar-26"], ["C", "1-Jan-26"], ["D", "Dec'25"]];
  assert.deepEqual(sortedColumn(rows, "Date", "asc").slice(1), ["Dec'25", "1-Jan-26", "5-Mar-26", "15-Mar-26"]);
});

test("sort_range keeps a Total row at the bottom", () => {
  const rows = [["Name", "Views"], ["A", "100"], ["B", "300"], ["C", "200"], ["Total", "600"]];
  assert.deepEqual(sortedColumn(rows, "Views", "desc", 0).slice(1), ["B", "C", "A", "Total"]);
});

test("sort_range ignores leading spaces and sorts ranges by their lower end", () => {
  const cities = [["Name", "City"], ["A", " delhi"], ["B", "Agra"], ["C", "mumbai"], ["D", "Bangalore"]];
  assert.deepEqual(sortedColumn(cities, "City", "asc", 0).slice(1), ["B", "D", "A", "C"]);
  const rates = [["Name", "Rate"], ["A", "₹1,20,000"], ["B", "Rs. 5000"], ["C", "2 Lakh"], ["E", "₹ 45K"], ["F", "10-20K"]];
  assert.deepEqual(sortedColumn(rates, "Rate", "desc", 0).slice(1), ["C", "A", "E", "F", "B"]);
});

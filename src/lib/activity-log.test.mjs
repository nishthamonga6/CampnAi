import assert from "node:assert/strict";
import test from "node:test";
import { workbookActivity } from "./activity-log.ts";

const sheet = (id, name, cells) => ({ id, name, cells, rowCount: 50, colCount: 12, colWidths: {}, rowHeights: {}, columnStyles: {}, merges: [], freeze: { rows: 0, cols: 0 }, conditionalFormats: [], validations: [], filter: null, banding: null });
const book = (...sheets) => ({ version: 1, id: "wb", sheets, activeSheetId: sheets[0]?.id, templates: [], defaultTemplateId: null, updatedAt: "" });
const at = new Date("2026-12-17T12:00:00Z");

test("an edit lists the cells that changed, before and after", () => {
  const before = book(sheet("b", "Budget", { A1: { v: "Item" }, B2: { v: 5000 } }));
  const after = book(sheet("b", "Budget", { A1: { v: "Item" }, B2: { v: 7250 }, B3: { f: "=SUM(B2:B2)" } }));
  const [entry, ...rest] = workbookActivity(before, after, "asha@campnai.com", at);
  assert.equal(rest.length, 0);
  assert.equal(entry.action, "edited sheet");
  assert.equal(entry.sheet, "Budget");
  assert.equal(entry.cellsChanged, 2);
  assert.deepEqual(entry.changes, [{ cell: "B2", before: "5000", after: "7250" }, { cell: "B3", before: "", after: "=SUM(B2:B2)" }]);
  assert.equal(entry.summary, 'asha@campnai.com edited "Budget": B2 5000 → 7250, B3 (empty) → =SUM(B2:B2)');
});

test("unchanged sheets are not logged; added, deleted and renamed ones are", () => {
  const before = book(sheet("a", "Same", { A1: { v: 1 } }), sheet("old", "Old", {}), sheet("r", "Leads", { A1: { v: 1 } }));
  const after = book(sheet("a", "Same", { A1: { v: 1 } }), sheet("r", "Leads 2026", { A1: { v: 1 } }), sheet("new", "New", { A1: { v: 1 } }));
  const entries = workbookActivity(before, after, "ravi@campnai.com", at);
  assert.deepEqual(entries.map((e) => [e.action, e.sheet]), [["edited sheet", "Leads 2026"], ["added sheet", "New"], ["deleted sheet", "Old"]]);
  assert.match(entries[0].summary, /renamed from "Leads"/);
});

test("formatting-only changes are counted without listing values", () => {
  const before = book(sheet("b", "Budget", { A1: { v: "Item" } }));
  const after = book(sheet("b", "Budget", { A1: { v: "Item", s: { bold: true } } }));
  const [entry] = workbookActivity(before, after, "asha@campnai.com", at);
  assert.equal(entry.cellsChanged, 1);
  assert.deepEqual(entry.changes, []);
  assert.equal(entry.summary, 'asha@campnai.com edited "Budget": formatting of 1 cell');
});

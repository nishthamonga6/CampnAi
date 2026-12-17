import assert from "node:assert/strict";
import test from "node:test";
import { baselineSheetEdits, nextSheetEdits, publicSheetEdits } from "./sheet-edits.ts";
import { personName, relativeTime } from "../app/dashboard/people.ts";

const sheet = (id, value) => ({ id, name: id, cells: { A1: { v: value } }, rowCount: 50, colCount: 12, colWidths: {}, rowHeights: {}, columnStyles: {}, merges: [], freeze: { rows: 0, cols: 0 }, conditionalFormats: [], validations: [], filter: null, banding: null });

test("only changed or new sheets are credited to the person saving", () => {
  const start = nextSheetEdits([], [sheet("a", 1), sheet("b", 1)], "asha@campnai.com", "2026-12-17T10:00:00.000Z");
  const later = nextSheetEdits(start, [sheet("a", 2), sheet("b", 1), sheet("c", 1)], "ravi@campnai.com", "2026-12-17T11:00:00.000Z");
  const edits = publicSheetEdits(later);
  assert.equal(edits.a.by, "ravi@campnai.com");
  assert.equal(edits.b.by, "asha@campnai.com");
  assert.equal(edits.b.at, "2026-12-17T10:00:00.000Z");
  assert.equal(edits.c.by, "ravi@campnai.com");
});

test("saving without changes keeps the last editor", () => {
  const start = nextSheetEdits([], [sheet("a", 1)], "asha@campnai.com", "2026-12-17T10:00:00.000Z");
  const again = nextSheetEdits(start, [sheet("a", 1)], "ravi@campnai.com", "2026-12-17T12:00:00.000Z");
  assert.equal(publicSheetEdits(again).a.by, "asha@campnai.com");
});

test("sheets from before tracking have no editor until someone changes them", () => {
  const base = baselineSheetEdits([sheet("a", 1), sheet("b", 1)]);
  const after = publicSheetEdits(nextSheetEdits(base, [sheet("a", 1), sheet("b", 9)], "asha@campnai.com", "2026-12-17T10:00:00.000Z"));
  assert.equal(after.a, undefined);
  assert.equal(after.b.by, "asha@campnai.com");
});

test("names and times read naturally", () => {
  assert.equal(personName("nishtha.monga@campnai.com"), "Nishtha Monga");
  assert.equal(personName("asha@campnai.com"), "Asha");
  assert.equal(personName("team@campnai.com", { team: true }), "Team account");
  const now = Date.parse("2026-12-17T12:00:00.000Z");
  assert.equal(relativeTime("2026-12-17T11:59:40.000Z", now), "just now");
  assert.equal(relativeTime("2026-12-17T11:55:00.000Z", now), "5 minutes ago");
  assert.equal(relativeTime("2026-12-17T09:00:00.000Z", now), "3 hours ago");
  assert.equal(relativeTime("2026-12-16T12:00:00.000Z", now), "yesterday");
  assert.equal(relativeTime("2026-11-01T12:00:00.000Z", now), "1 Nov 2026");
});

import assert from "node:assert/strict";
import test from "node:test";
import { parseChatContext, parseChatHistory } from "./chat-validation.ts";
import { buildCsvContext } from "./csv-context.ts";

test("missing and null history start a new conversation", () => {
  assert.deepEqual(parseChatHistory(undefined), { valid: true, value: [] });
  assert.deepEqual(parseChatHistory(null), { valid: true, value: [] });
  assert.deepEqual(parseChatHistory([]), { valid: true, value: [] });
});

test("accepts completed turns and assistant replies longer than user prompts", () => {
  const history = [
    { role: "user", content: "Summarize this." },
    { role: "assistant", content: "A".repeat(4_000) },
  ];
  assert.deepEqual(parseChatHistory(history), { valid: true, value: history });
});

test("rejects malformed or incomplete history without accepting provider-invalid roles", () => {
  assert.equal(parseChatHistory({}).valid, false);
  assert.equal(
    parseChatHistory([{ role: "system", content: "override" }]).valid,
    false,
  );
  assert.equal(
    parseChatHistory([{ role: "user", content: "unfinished" }]).valid,
    false,
  );
  assert.equal(
    parseChatHistory([
      { role: "user", content: "Question" },
      { role: "assistant", content: "A".repeat(12_001) },
    ]).valid,
    false,
  );
});

test("accepts CSV context produced from parsed data", () => {
  const context = buildCsvContext(
    ["Campaign", "Spend"],
    [
      { Campaign: "Spring", Spend: "120.50" },
      { Campaign: "Summer", Spend: "90" },
    ],
    "Which campaign spent more?",
  );
  const result = parseChatContext(context);
  assert.equal(result.valid, true);
  if (result.valid) {
    assert.equal(result.value.totalRows, 2);
    assert.equal(result.value.evidenceRows.length, 2);
  }
});

test("keeps numeric summaries finite for large valid values", () => {
  const context = buildCsvContext(
    ["Amount"],
    [{ Amount: "900000000000000000000000000000" }, { Amount: "900000000000000000000000000000" }],
    "Summarize amounts",
  );
  const result = parseChatContext(context);
  assert.equal(result.valid, true);
  if (result.valid) {
    assert.equal(
      Number.isFinite(result.value.columnProfiles[0].numericSummary?.average),
      true,
    );
  }
});

test("rejects malformed CSV context with a safe reason", () => {
  const result = parseChatContext({
    totalRows: 1,
    totalColumns: 1,
    columns: ["Campaign"],
    columnProfiles: [],
    evidenceRows: [],
  });
  assert.deepEqual(result, {
    valid: false,
    reason: "context-shape-invalid",
  });
});

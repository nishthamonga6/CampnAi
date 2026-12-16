import assert from "node:assert/strict";
import test from "node:test";
import { parseOpenAIResponse, toOpenAITools } from "./openai-assistant.ts";

test("OpenAI tool schemas retain workbook parameters", () => {
  const tools = toOpenAITools([{
    name: "sort_range",
    description: "Sort sheet rows.",
    input_schema: {
      type: "object",
      properties: { sheet: { type: "string" } },
      required: ["sheet"],
      additionalProperties: false,
    },
  }]);

  assert.deepEqual(tools, [{
    type: "function",
    name: "sort_range",
    description: "Sort sheet rows.",
    parameters: {
      type: "object",
      properties: { sheet: { type: "string" } },
      required: ["sheet"],
      additionalProperties: false,
    },
    strict: false,
  }]);
});

test("OpenAI response parsing returns assistant text and workbook tool calls", () => {
  const parsed = parseOpenAIResponse({
    output: [
      { type: "message", content: [{ type: "output_text", text: "Sorting the sheet." }] },
      { type: "function_call", call_id: "call-1", name: "sort_range", arguments: '{"sheet":"Clients"}' },
    ],
  });

  assert.equal(parsed.text, "Sorting the sheet.");
  assert.deepEqual(parsed.calls, [{
    callId: "call-1",
    name: "sort_range",
    input: { sheet: "Clients" },
  }]);
});

test("OpenAI response parsing rejects malformed tool arguments", () => {
  assert.throws(
    () => parseOpenAIResponse({ output: [{ type: "function_call", call_id: "call-1", name: "sort_range", arguments: "{" }] }),
    /invalid tool arguments/i,
  );
});

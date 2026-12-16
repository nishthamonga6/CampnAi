import type Anthropic from "@anthropic-ai/sdk";
import { NextResponse } from "next/server";
import { getAIConfiguration } from "@/lib/ai-config";
import { getTeamSession } from "@/lib/auth";
import { claudeModel, createClaudeClient, describeClaudeError, fallbackParams } from "@/lib/claude";
import { parseChatHistory } from "@/lib/chat-validation";
import { colToLetters, rangeToA1 } from "@/lib/workbook/address";
import { buildSheetView } from "@/lib/workbook/display";
import { findSheet, usedRange } from "@/lib/workbook/model";
import { parseOpenAIResponse, toOpenAITools } from "@/lib/openai-assistant";
import {
  OperationError,
  READ_ONLY_TOOLS,
  runAndFocus,
  workbookOverview,
  type EngineContext,
  type RecordedOperation,
} from "@/lib/workbook/operations";
import { SHEET_TOOLS } from "@/lib/workbook/tools";
import type { Sheet, Workbook } from "@/lib/workbook/types";
import { parseSheet, parseWorkbook } from "@/lib/workbook/validate";

export const runtime = "nodejs";
export const maxDuration = 300;

const MAX_COMPRESSED_BYTES = 4_300_000;
const MAX_JSON_BYTES = 60_000_000;
const MAX_IMAGE_BASE64 = 3_000_000;
const MAX_OUTPUT_TOKENS = 16_000;
const REQUEST_TIMEOUT_MS = 120_000;
const TIME_BUDGET_MS = 240_000;
const PREVIEW_ROWS = 25;
const PREVIEW_COLS = 26;
const GEMINI_RETRY_DELAYS_MS = [1_000, 2_500, 5_000];
const MAX_QUOTA_WAIT_MS = 60_000;

/** Reads the wait Google suggests in a 429 reply (google.rpc.RetryInfo), in milliseconds. */
function geminiRetryDelayMs(body: unknown): number | null {
  const details = isRecord(body) && isRecord(body.error) && Array.isArray(body.error.details) ? body.error.details : [];
  for (const detail of details) {
    if (isRecord(detail) && typeof detail.retryDelay === "string") {
      const seconds = Number.parseFloat(detail.retryDelay);
      if (Number.isFinite(seconds)) return Math.ceil(seconds * 1000) + 250;
    }
  }
  return null;
}

const SYSTEM_PROMPT = `You are CampnAi, the AI assistant built into the team's spreadsheet workspace. You combine a capable general assistant with hands-on control of the user's workbook through tools.

How to work:
- Work out what the user actually wants and do it with the tools, rather than explaining how they could do it themselves. Combine tools in a sensible order for multi-step requests, and check the tool results.
- Answer general, business, writing, email-drafting and analysis questions directly. Use the workbook only when it is relevant.
- For data questions, read the data with read_range or find_rows; never invent figures, rows or results. Show amounts with the currency of the cells' number format; if the cells have no currency format, give plain numbers without a currency symbol. When you add a currency format and the data does not say which currency, use Indian rupees (₹).
- When an instruction is general ("make this look professional"), choose a tasteful, consistent result yourself: a clear header, readable widths, sensible number and date formats, light borders or alternating rows, frozen header. Ask a question only when essential information is missing and no reasonable default exists.
- Keep existing data unless the user asks to change or remove it. Tools refuse to discard data; if one does, explain and ask before retrying with the override.
- The user may attach a reference: a spreadsheet (call analyze_reference_format with source "reference", then apply_template or the formatting tools), or a screenshot (read the layout, colors, fonts and formats from the image and reproduce them with the formatting tools). Say which properties could not be reproduced.
- The selected range in the context is what "this", "these cells" or "here" refers to.
- The workbook can hold many sheets (tabs), all listed in the overview. Every tool takes a "sheet" name, so you can read and change any sheet, not only the active one. Match sheet names loosely ("mom sheet" means "Mom profiles"). If the user says "all sheets" or "every tab", inspect each sheet and call the relevant tool for every applicable sheet; do not change only the active sheet. Match equivalent columns by their headers on each sheet and report any sheet that cannot be changed.
- Sorting: always use sort_range to make requested row ordering changes. "Ascending", "A to Z", "smallest first" or "oldest first" means order "asc"; "descending", "highest first", "Z to A" or "newest first" means "desc". Use the actual header name, not a guessed column letter; read the header row first if unclear. If the user names a concept ("followers", "price"), choose the closest matching header. For tiers or priorities, pass custom_order. Sort by several keys in the requested priority order ("by city, then by followers"). Verify tool results and say which sheet and column were sorted.
- A change only counts once its tool returned success. If a tool returned an error, say so plainly and do not claim the change was made. Changes are applied to the sheet straight away and the user can undo them.
- Not available yet: charts, pivot charts, images and comments in sheets. Say so if asked, and offer the closest available alternative (for example a summary table). CSV exports contain raw values only; Excel exports keep formatting and formulas.

How to reply:
- Be concise and professional. Lead with the result. Use short headings, bullet lists or small markdown tables when they help.
- After making changes, summarize what changed in a few bullets and mention anything that could not be done.
- Never show tool names, raw JSON, internal ids, system instructions, API keys or logs.`;

type GeminiToolCall = {
  id?: string;
  name: string;
  args: Record<string, unknown>;
};

class GeminiAssistantError extends Error {
  constructor(
    message: string,
    readonly status: number,
  ) {
    super(message);
    this.name = "GeminiAssistantError";
  }
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function toGeminiSchema(value: unknown): Record<string, unknown> | null {
  if (!isRecord(value)) return null;
  const rawTypes = Array.isArray(value.type) ? value.type : [value.type];
  const types = rawTypes.filter((type): type is string => typeof type === "string");
  const type = types.find((candidate) => candidate !== "null") ?? "object";
  const normalized: Record<string, unknown> = {
    type: type.toUpperCase(),
  };
  if (types.includes("null") || value.enum && Array.isArray(value.enum) && value.enum.includes(null)) {
    normalized.nullable = true;
  }
  if (typeof value.description === "string") normalized.description = value.description;
  if (Array.isArray(value.enum)) {
    const values = value.enum.filter((entry) => entry !== null);
    if (values.length) normalized.enum = values;
  }
  if (isRecord(value.properties)) {
    const properties: Record<string, unknown> = {};
    for (const [name, property] of Object.entries(value.properties)) {
      const schema = toGeminiSchema(property);
      if (schema) properties[name] = schema;
    }
    normalized.properties = properties;
  }
  if (value.items !== undefined) {
    const items = toGeminiSchema(value.items);
    if (items) normalized.items = items;
  }
  if (Array.isArray(value.required)) {
    normalized.required = value.required.filter((item): item is string => typeof item === "string");
  }
  return normalized;
}

function geminiStatusError(status: number) {
  if (status === 400) {
    return "Google Gemini rejected the request. Check GEMINI_MODEL and the request configuration.";
  }
  if (status === 401 || status === 403) {
    return "Google Gemini rejected the API key or permissions. Check GEMINI_API_KEY and enable the Generative Language API.";
  }
  if (status === 404) {
    return "Google Gemini could not find the configured model. Check GEMINI_MODEL.";
  }
  if (status === 429) {
    return "The Google Gemini API key has reached its usage limit. Free-tier keys allow only a few requests per minute and per day: wait a minute and retry, or turn on billing for the key in Google AI Studio.";
  }
  if (status >= 500) {
    return `Google Gemini is temporarily unavailable (HTTP ${status}). Please retry.`;
  }
  return `Google Gemini rejected the request (HTTP ${status}). Check the API configuration and try again.`;
}

async function readBody(request: Request): Promise<unknown> {
  const buffer = await request.arrayBuffer();
  if (buffer.byteLength > MAX_COMPRESSED_BYTES) throw new RangeError("too-large");
  let bytes: Uint8Array;
  if (request.headers.get("x-body-encoding") === "gzip") {
    const stream = new Blob([buffer]).stream().pipeThrough(new DecompressionStream("gzip"));
    const reader = stream.getReader();
    const chunks: Uint8Array[] = [];
    let total = 0;
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      total += value.byteLength;
      if (total > MAX_JSON_BYTES) {
        await reader.cancel();
        throw new RangeError("too-large");
      }
      chunks.push(value);
    }
    bytes = new Uint8Array(total);
    let offset = 0;
    for (const chunk of chunks) {
      bytes.set(chunk, offset);
      offset += chunk.byteLength;
    }
  } else {
    bytes = new Uint8Array(buffer);
  }
  return JSON.parse(new TextDecoder().decode(bytes));
}

function previewSheet(workbook: Workbook, sheet: Sheet) {
  const used = usedRange(sheet);
  if (!used) return `Sheet "${sheet.name}" is empty.`;
  const view = buildSheetView(workbook, sheet);
  const lastRow = Math.min(used.r2, PREVIEW_ROWS - 1);
  const lastCol = Math.min(used.c2, PREVIEW_COLS - 1);
  const lines = [["", ...Array.from({ length: lastCol + 1 }, (_, c) => colToLetters(c))].join("\t")];
  for (let row = 0; row <= lastRow; row++) {
    const cells = [String(row + 1)];
    for (let col = 0; col <= lastCol; col++) {
      cells.push(view.display(row, col).text.replace(/[\t\n]+/g, " ").slice(0, 60));
    }
    lines.push(cells.join("\t"));
  }
  const more = used.r2 > lastRow || used.c2 > lastCol ? `\n(Showing ${rangeToA1({ r1: 0, c1: 0, r2: lastRow, c2: lastCol })} of ${rangeToA1({ r1: 0, c1: 0, r2: used.r2, c2: used.c2 })}; use read_range or find_rows for the rest.)` : "";
  return `Active sheet "${sheet.name}" (displayed values):\n${lines.join("\n")}${more}`;
}

function buildContext(workbook: Workbook, selection: { sheetId?: string; range?: string } | null, reference: Sheet | null, imageName: string | null, today: string) {
  const active = findSheet(workbook, workbook.activeSheetId)!;
  const parts = [
    `Today: ${today}`,
    `Workbook overview (JSON): ${JSON.stringify(workbookOverview(workbook))}`,
    previewSheet(workbook, active),
  ];
  if (selection?.range) {
    const sheet = findSheet(workbook, selection.sheetId) ?? active;
    parts.push(`Selected range: ${selection.range} on sheet "${sheet.name}".`);
  }
  if (reference) {
    const used = usedRange(reference);
    parts.push(`Attached reference spreadsheet "${reference.name}" (${used ? rangeToA1(used) : "empty"}). Use source "reference" with analyze_reference_format, apply_template or save_template.`);
  }
  if (imageName) parts.push(`Attached reference image: "${imageName}" (shown above).`);
  return `<workbook_context>\n${parts.join("\n\n")}\n</workbook_context>`;
}

async function runGeminiAssistant({
  apiKey,
  question,
  history,
  workbook: initialWorkbook,
  selection,
  reference,
  image,
  today,
}: {
  apiKey: string;
  question: string;
  history: Array<{ role: "user" | "assistant"; content: string }>;
  workbook: Workbook;
  selection: { sheetId?: string; range?: string } | null;
  reference: Sheet | null;
  image: { mediaType: "image/png" | "image/jpeg" | "image/webp" | "image/gif"; data: string; name: string } | null;
  today: string;
}) {
  const model = process.env.GEMINI_MODEL?.trim() || "gemini-3.5-flash-lite";
  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`;
  const contents: Array<{ role: string; parts: Array<Record<string, unknown>> }> = history.map((message) => ({
    role: message.role === "assistant" ? "model" : "user",
    parts: [{ text: message.content }],
  }));
  const userParts: Array<Record<string, unknown>> = [
    { text: `${buildContext(initialWorkbook, selection, reference, image?.name ?? null, today)}\n\n${question}` },
  ];
  if (image) userParts.unshift({ inlineData: { mimeType: image.mediaType, data: image.data } });
  contents.push({ role: "user", parts: userParts });

  const operations: RecordedOperation[] = [];
  let workbook = initialWorkbook;
  let answer = "";
  let undoQueued = false;
  let stoppedEarly = false;
  const started = Date.now();
  const now = new Date().toISOString();
  const functionDeclarations = SHEET_TOOLS.map((tool) => ({
    name: tool.name,
    description: tool.description,
    parameters: toGeminiSchema(tool.input_schema) ?? { type: "OBJECT", properties: {} },
  }));

  try {
    for (;;) {
      if (Date.now() - started > TIME_BUDGET_MS) {
        stoppedEarly = true;
        break;
      }

      const requestBody = JSON.stringify({
        systemInstruction: { parts: [{ text: SYSTEM_PROMPT }] },
        contents,
        tools: [{ functionDeclarations }],
        generationConfig: { maxOutputTokens: MAX_OUTPUT_TOKENS },
      });
      let response: Response | null = null;
      // Gemini often answers 429/5xx when briefly overloaded; retry a few times before giving up.
      for (let attempt = 0; ; attempt++) {
        let networkError: unknown = null;
        try {
          response = await fetch(endpoint, {
            method: "POST",
            headers: { "Content-Type": "application/json", "x-goog-api-key": apiKey },
            body: requestBody,
            signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
            cache: "no-store",
          });
        } catch (error) {
          networkError = error;
        }
        const retriable = networkError
          ? !(networkError instanceof Error && networkError.name === "TimeoutError")
          : response!.status === 429 || response!.status >= 500;
        let delay: number | undefined = GEMINI_RETRY_DELAYS_MS[attempt];
        if (retriable && delay !== undefined && response?.status === 429) {
          // A quota reply says how long to wait ("retryDelay": "12s"); honour it when short.
          const suggested = await response.clone().json().then(geminiRetryDelayMs, () => null);
          if (suggested !== null) delay = suggested <= MAX_QUOTA_WAIT_MS ? Math.max(delay, suggested) : undefined;
        }
        if (!retriable || delay === undefined || Date.now() - started + delay > TIME_BUDGET_MS) {
          if (networkError) {
            const timedOut = networkError instanceof Error && networkError.name === "TimeoutError";
            throw new GeminiAssistantError(
              timedOut ? "Google Gemini took too long to respond. Please retry." : "Could not connect to Google Gemini. Check the server connection and try again.",
              502,
            );
          }
          break;
        }
        await response?.body?.cancel().catch(() => {});
        await new Promise((resolve) => setTimeout(resolve, delay + Math.random() * 250));
      }
      if (!response) throw new GeminiAssistantError("Could not connect to Google Gemini. Please retry.", 502);

      if (!response.ok) {
        console.error("[ai/assistant] Gemini API error", { status: response.status });
        throw new GeminiAssistantError(geminiStatusError(response.status), response.status === 429 ? 429 : response.status >= 500 ? 503 : 502);
      }

      let result: unknown;
      try {
        result = await response.json();
      } catch (error) {
        if (error instanceof SyntaxError) {
          throw new GeminiAssistantError("Google Gemini returned an unreadable response. Please retry.", 502);
        }
        throw error;
      }

      const candidate = isRecord(result) && Array.isArray(result.candidates)
        ? result.candidates.find(isRecord)
        : undefined;
      const content = candidate && isRecord(candidate.content) ? candidate.content : null;
      const parts = content && Array.isArray(content.parts)
        ? content.parts.filter(isRecord)
        : [];
      if (!parts.length) {
        answer = candidate && candidate.finishReason === "SAFETY"
          ? "I can't help with that request. Try rephrasing it."
          : "Google Gemini did not return a usable response. Please retry.";
        break;
      }

      contents.push({ role: "model", parts });
      // Gemini splits one reply across several text parts, sometimes mid-sentence: join them as-is.
      const text = parts
        .filter((part) => typeof part.text === "string" && part.thought !== true)
        .map((part) => part.text as string)
        .join("")
        .trim();
      const calls: GeminiToolCall[] = parts.flatMap((part) => {
        if (!isRecord(part.functionCall) || typeof part.functionCall.name !== "string") return [];
        return [{
          id: typeof part.functionCall.id === "string" ? part.functionCall.id : undefined,
          name: part.functionCall.name,
          args: isRecord(part.functionCall.args) ? part.functionCall.args : {},
        }];
      });
      if (!calls.length) {
        answer = text;
        break;
      }

      const results: Array<Record<string, unknown>> = [];
      for (const call of calls) {
        if (undoQueued && !READ_ONLY_TOOLS.has(call.name)) {
          results.push({
            functionResponse: {
              name: call.name,
              ...(call.id ? { id: call.id } : {}),
              response: { error: "An undo is pending. Make no further changes in this turn; tell the user the undo will be applied." },
            },
          });
          continue;
        }
        const ids: string[] = [];
        const ctx: EngineContext = {
          now,
          reference,
          newId: () => {
            const id = crypto.randomUUID();
            ids.push(id);
            return id;
          },
        };
        try {
          const outcome = runAndFocus(workbook, call.name, call.args, ctx);
          workbook = outcome.workbook;
          if (outcome.mutated || outcome.clientAction) {
            operations.push({
              tool: call.name,
              input: outcome.recordedInput ?? call.args,
              ids,
              summary: outcome.summary,
              structural: outcome.structural,
              focusSheetId: outcome.focusSheetId,
              clientAction: outcome.clientAction,
            });
          }
          if (outcome.clientAction?.type === "undo") undoQueued = true;
          const payload = outcome.data === undefined ? outcome.summary : `${outcome.summary}\n${JSON.stringify(outcome.data)}`;
          results.push({
            functionResponse: {
              name: call.name,
              ...(call.id ? { id: call.id } : {}),
              response: { result: payload.slice(0, 60_000) },
            },
          });
        } catch (error) {
          const message = error instanceof OperationError ? error.message : "The operation failed unexpectedly.";
          if (!(error instanceof OperationError)) console.error("[ai/assistant] operation crashed", { tool: call.name, error });
          results.push({
            functionResponse: {
              name: call.name,
              ...(call.id ? { id: call.id } : {}),
              response: { error: message },
            },
          });
        }
      }
      contents.push({ role: "user", parts: results });
    }
  } catch (error) {
    if (!(error instanceof GeminiAssistantError)) throw error;
    if (!operations.length) {
      return NextResponse.json({ error: error.message }, { status: error.status });
    }
    answer = `${error.message} Changes made before the interruption are listed below.`;
  }

  if (stoppedEarly) {
    answer = `${answer ? `${answer}\n\n` : ""}This request took too long, so I stopped partway. The changes completed so far are listed below; ask me to continue.`;
  }
  if (!answer) answer = operations.length ? "Done. Here is what changed:" : "I couldn't produce an answer. Please try again.";

  return NextResponse.json(
    { answer, operations, now, structural: operations.some((op) => op.structural) },
    { headers: { "Cache-Control": "no-store" } },
  );
}

class OpenAIAssistantError extends Error {
  constructor(
    message: string,
    readonly status: number,
  ) {
    super(message);
    this.name = "OpenAIAssistantError";
  }
}

function openAIStatusError(status: number) {
  if (status === 400) return "OpenAI rejected the assistant request. Check OPENAI_MODEL and the request configuration.";
  if (status === 401 || status === 403) return "OpenAI rejected the API key or permissions. Check OPENAI_API_KEY.";
  if (status === 404) return "OpenAI could not find the configured model. Check OPENAI_MODEL.";
  if (status === 429) return "OpenAI's usage limit has been reached. Check the key's quota and billing, then retry.";
  if (status >= 500) return `OpenAI is temporarily unavailable (HTTP ${status}). Please retry.`;
  return `OpenAI rejected the assistant request (HTTP ${status}). Check the API configuration and try again.`;
}

async function runOpenAIAssistant({
  apiKey,
  question,
  history,
  workbook: initialWorkbook,
  selection,
  reference,
  image,
  today,
}: {
  apiKey: string;
  question: string;
  history: Array<{ role: "user" | "assistant"; content: string }>;
  workbook: Workbook;
  selection: { sheetId?: string; range?: string } | null;
  reference: Sheet | null;
  image: { mediaType: "image/png" | "image/jpeg" | "image/webp" | "image/gif"; data: string; name: string } | null;
  today: string;
}) {
  const model = process.env.OPENAI_MODEL?.trim() || "gpt-6.2-sol";
  const input: Array<Record<string, unknown>> = history.map((message) => ({
    role: message.role,
    content: message.content,
  }));
  const userContent: Array<Record<string, unknown>> = [
    { type: "input_text", text: `${buildContext(initialWorkbook, selection, reference, image?.name ?? null, today)}\n\n${question}` },
  ];
  if (image) {
    userContent.unshift({
      type: "input_image",
      image_url: `data:${image.mediaType};base64,${image.data}`,
    });
  }
  input.push({ role: "user", content: userContent });

  const operations: RecordedOperation[] = [];
  let workbook = initialWorkbook;
  let answer = "";
  let undoQueued = false;
  let stoppedEarly = false;
  const started = Date.now();
  const now = new Date().toISOString();
  const tools = toOpenAITools(SHEET_TOOLS);

  try {
    for (;;) {
      if (Date.now() - started > TIME_BUDGET_MS) {
        stoppedEarly = true;
        break;
      }

      let response: Response;
      try {
        response = await fetch("https://api.openai.com/v1/responses", {
          method: "POST",
          headers: { "Content-Type": "application/json", Authorization: `Bearer ${apiKey}` },
          body: JSON.stringify({
            model,
            instructions: SYSTEM_PROMPT,
            input,
            tools,
            max_output_tokens: MAX_OUTPUT_TOKENS,
            store: false,
          }),
          signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
          cache: "no-store",
        });
      } catch (error) {
        const timedOut = error instanceof Error && error.name === "TimeoutError";
        throw new OpenAIAssistantError(
          timedOut ? "OpenAI took too long to respond. Please retry." : "Could not connect to OpenAI. Check the server connection and try again.",
          502,
        );
      }

      if (!response.ok) {
        console.error("[ai/assistant] OpenAI API error", { status: response.status });
        throw new OpenAIAssistantError(openAIStatusError(response.status), response.status === 429 ? 429 : response.status >= 500 ? 503 : 502);
      }

      let result: unknown;
      try {
        result = await response.json();
      } catch (error) {
        if (error instanceof SyntaxError) {
          throw new OpenAIAssistantError("OpenAI returned an unreadable response. Please retry.", 502);
        }
        throw error;
      }

      let parsed: ReturnType<typeof parseOpenAIResponse>;
      try {
        parsed = parseOpenAIResponse(result);
      } catch {
        throw new OpenAIAssistantError("OpenAI returned an invalid assistant response. Please retry.", 502);
      }
      input.push(...parsed.output);
      if (!parsed.calls.length) {
        answer = parsed.text;
        break;
      }

      const results: Array<Record<string, unknown>> = [];
      for (const call of parsed.calls) {
        if (undoQueued && !READ_ONLY_TOOLS.has(call.name)) {
          results.push({
            type: "function_call_output",
            call_id: call.callId,
            output: "An undo is pending. Make no further changes in this turn; tell the user the undo will be applied.",
          });
          continue;
        }
        const ids: string[] = [];
        const ctx: EngineContext = {
          now,
          reference,
          newId: () => {
            const id = crypto.randomUUID();
            ids.push(id);
            return id;
          },
        };
        try {
          const outcome = runAndFocus(workbook, call.name, call.input, ctx);
          workbook = outcome.workbook;
          if (outcome.mutated || outcome.clientAction) {
            operations.push({
              tool: call.name,
              input: outcome.recordedInput ?? call.input,
              ids,
              summary: outcome.summary,
              structural: outcome.structural,
              focusSheetId: outcome.focusSheetId,
              clientAction: outcome.clientAction,
            });
          }
          if (outcome.clientAction?.type === "undo") undoQueued = true;
          const output = outcome.data === undefined ? outcome.summary : `${outcome.summary}\n${JSON.stringify(outcome.data)}`;
          results.push({ type: "function_call_output", call_id: call.callId, output: output.slice(0, 60_000) });
        } catch (error) {
          const message = error instanceof OperationError ? error.message : "The operation failed unexpectedly.";
          if (!(error instanceof OperationError)) console.error("[ai/assistant] operation crashed", { tool: call.name, error });
          results.push({ type: "function_call_output", call_id: call.callId, output: `Error: ${message}` });
        }
      }
      input.push(...results);
    }
  } catch (error) {
    if (!(error instanceof OpenAIAssistantError)) throw error;
    if (!operations.length) {
      return NextResponse.json({ error: error.message }, { status: error.status });
    }
    answer = `${error.message} Changes made before the interruption are listed below.`;
  }

  if (stoppedEarly) {
    answer = `${answer ? `${answer}\n\n` : ""}This request took too long, so I stopped partway. The changes completed so far are listed below; ask me to continue.`;
  }
  if (!answer) answer = operations.length ? "Done. Here is what changed:" : "I couldn't produce an answer. Please try again.";

  return NextResponse.json(
    { answer, operations, now, structural: operations.some((op) => op.structural) },
    { headers: { "Cache-Control": "no-store" } },
  );
}

export async function POST(request: Request) {
  const session = await getTeamSession();
  if (!session) {
    return NextResponse.json({ error: "Sign in to use the AI assistant." }, { status: 401 });
  }

  const aiConfiguration = getAIConfiguration();
  if (aiConfiguration.status !== "ready") {
    return NextResponse.json(
      { error: "The spreadsheet assistant needs a supported AI provider and its API key configured on the server." },
      { status: 503 },
    );
  }

  let body: unknown;
  try {
    body = await readBody(request);
  } catch (error) {
    if (error instanceof RangeError) {
      return NextResponse.json({ error: "This workbook is too large to send to the assistant. Split it into smaller sheets." }, { status: 413 });
    }
    return NextResponse.json({ error: "Invalid assistant request." }, { status: 400 });
  }
  if (!isRecord(body) || typeof body.question !== "string" || !body.question.trim() || body.question.length > 4000) {
    return NextResponse.json({ error: "Enter a request up to 4,000 characters." }, { status: 400 });
  }
  const question = body.question.trim();
  const history = parseChatHistory(body.history);
  if (!history.valid) {
    return NextResponse.json({ error: "Previous chat history is invalid. Clear the chat and try again." }, { status: 400 });
  }
  const parsedWorkbook = parseWorkbook(body.workbook);
  if (!parsedWorkbook) {
    return NextResponse.json({ error: "The workbook data is invalid. Refresh the page and try again." }, { status: 400 });
  }
  let workbook: Workbook = parsedWorkbook;
  const reference = isRecord(body.reference) ? parseSheet(body.reference, { cells: 200_000 }) : null;
  let image: { mediaType: "image/png" | "image/jpeg" | "image/webp" | "image/gif"; data: string; name: string } | null = null;
  if (isRecord(body.image)) {
    const mediaType = body.image.mediaType;
    const data = body.image.data;
    if (
      typeof data === "string" &&
      data.length <= MAX_IMAGE_BASE64 &&
      /^[A-Za-z0-9+/=]+$/.test(data) &&
      (mediaType === "image/png" || mediaType === "image/jpeg" || mediaType === "image/webp" || mediaType === "image/gif")
    ) {
      image = { mediaType, data, name: typeof body.image.name === "string" ? body.image.name.slice(0, 100) : "image" };
    } else {
      return NextResponse.json({ error: "The attached image is invalid or larger than about 2 MB." }, { status: 400 });
    }
  }
  const selection = isRecord(body.selection)
    ? { sheetId: typeof body.selection.sheetId === "string" ? body.selection.sheetId : undefined, range: typeof body.selection.range === "string" ? body.selection.range.slice(0, 40) : undefined }
    : null;
  const today = typeof body.today === "string" && /^\d{4}-\d{2}-\d{2}$/.test(body.today) ? body.today : new Date().toISOString().slice(0, 10);

  if (aiConfiguration.provider === "openai") {
    return runOpenAIAssistant({
      apiKey: aiConfiguration.apiKey,
      question,
      history: history.value,
      workbook,
      selection,
      reference,
      image,
      today,
    });
  }

  if (aiConfiguration.provider === "gemini") {
    return runGeminiAssistant({
      apiKey: aiConfiguration.apiKey,
      question,
      history: history.value,
      workbook,
      selection,
      reference,
      image,
      today,
    });
  }

  const now = new Date().toISOString();
  const userContent: Anthropic.Beta.BetaContentBlockParam[] = [];
  if (image) {
    userContent.push({ type: "image", source: { type: "base64", media_type: image.mediaType, data: image.data } });
  }
  userContent.push({ type: "text", text: `${buildContext(workbook, selection, reference, image?.name ?? null, today)}\n\n${question}` });

  const messages: Anthropic.Beta.BetaMessageParam[] = [
    ...history.value.map((m) => ({ role: m.role, content: m.content })),
    { role: "user", content: userContent },
  ];

  const model = claudeModel();
  const client = createClaudeClient(aiConfiguration.apiKey, REQUEST_TIMEOUT_MS);
  const operations: RecordedOperation[] = [];
  const started = Date.now();
  let answer = "";
  let undoQueued = false;
  let stoppedEarly = false;

  try {
    for (;;) {
      if (Date.now() - started > TIME_BUDGET_MS) {
        stoppedEarly = true;
        break;
      }
      const response = await client.beta.messages.create({
        model,
        max_tokens: MAX_OUTPUT_TOKENS,
        system: SYSTEM_PROMPT,
        tools: SHEET_TOOLS,
        cache_control: { type: "ephemeral" },
        messages,
        ...fallbackParams(model),
      });

      if (response.stop_reason === "refusal") {
        answer = "I can't help with that request. Try rephrasing it.";
        break;
      }
      messages.push({ role: "assistant", content: response.content });
      const text = response.content
        .filter((block): block is Anthropic.Beta.BetaTextBlock => block.type === "text")
        .map((block) => block.text)
        .join("\n")
        .trim();
      if (response.stop_reason !== "tool_use") {
        answer = text;
        if (response.stop_reason === "max_tokens" && !answer) answer = "The reply was cut off. Ask for a shorter answer or split the request.";
        break;
      }

      const results: Anthropic.Beta.BetaToolResultBlockParam[] = [];
      for (const block of response.content) {
        if (block.type !== "tool_use") continue;
        const input = isRecord(block.input) ? block.input : {};
        if (undoQueued && !READ_ONLY_TOOLS.has(block.name)) {
          results.push({ type: "tool_result", tool_use_id: block.id, is_error: true, content: "An undo is pending. Make no further changes in this turn; tell the user the undo will be applied." });
          continue;
        }
        const ids: string[] = [];
        const ctx: EngineContext = {
          now,
          reference,
          newId: () => {
            const id = crypto.randomUUID();
            ids.push(id);
            return id;
          },
        };
        try {
          const outcome = runAndFocus(workbook, block.name, input, ctx);
          workbook = outcome.workbook;
          if (outcome.mutated || outcome.clientAction) {
            operations.push({
              tool: block.name,
              input: outcome.recordedInput ?? input,
              ids,
              summary: outcome.summary,
              structural: outcome.structural,
              focusSheetId: outcome.focusSheetId,
              clientAction: outcome.clientAction,
            });
          }
          if (outcome.clientAction?.type === "undo") undoQueued = true;
          const payload = outcome.data === undefined ? outcome.summary : `${outcome.summary}\n${JSON.stringify(outcome.data)}`;
          results.push({ type: "tool_result", tool_use_id: block.id, content: payload.slice(0, 60_000) });
        } catch (error) {
          const message = error instanceof OperationError ? error.message : "The operation failed unexpectedly.";
          if (!(error instanceof OperationError)) console.error("[ai/assistant] operation crashed", { tool: block.name, error });
          results.push({ type: "tool_result", tool_use_id: block.id, is_error: true, content: message });
        }
      }
      messages.push({ role: "user", content: results });
    }
  } catch (error) {
    const described = describeClaudeError(error);
    if (!described) throw error;
    if (!operations.length) {
      return NextResponse.json({ error: described.message }, { status: described.status });
    }
    answer = `${described.message} Changes made before the interruption are listed below.`;
  }

  if (stoppedEarly) {
    answer = `${answer ? `${answer}\n\n` : ""}This request took too long, so I stopped partway. The changes completed so far are listed below; ask me to continue.`;
  }
  if (!answer) answer = operations.length ? "Done. Here is what changed:" : "I couldn't produce an answer. Please try again.";

  return NextResponse.json(
    {
      answer,
      operations,
      now,
      structural: operations.some((op) => op.structural),
    },
    { headers: { "Cache-Control": "no-store" } },
  );
}

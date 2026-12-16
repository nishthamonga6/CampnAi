export type OpenAIToolDefinition = {
  name: string;
  description?: string;
  input_schema: Record<string, unknown>;
};

export type OpenAIFunctionCall = {
  callId: string;
  name: string;
  input: Record<string, unknown>;
};

export type OpenAIResponseData = {
  text: string;
  output: Array<Record<string, unknown>>;
  calls: OpenAIFunctionCall[];
};

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

export function toOpenAITools(tools: readonly OpenAIToolDefinition[]) {
  return tools.map(({ name, description, input_schema }) => ({
    type: "function" as const,
    name,
    description: description ?? "",
    parameters: input_schema,
    strict: false,
  }));
}

export function parseOpenAIResponse(value: unknown): OpenAIResponseData {
  if (!isRecord(value) || !Array.isArray(value.output)) {
    throw new Error("OpenAI returned an invalid response.");
  }

  const output = value.output.filter(isRecord);
  const text = output
    .flatMap((item) =>
      item.type === "message" && Array.isArray(item.content) ? item.content.filter(isRecord) : [],
    )
    .filter((block) => block.type === "output_text" && typeof block.text === "string")
    .map((block) => block.text as string)
    .join("\n")
    .trim();

  const calls: OpenAIFunctionCall[] = [];
  for (const item of output) {
    if (item.type !== "function_call") continue;
    if (typeof item.call_id !== "string" || typeof item.name !== "string" || typeof item.arguments !== "string") {
      throw new Error("OpenAI returned an invalid tool call.");
    }
    let input: unknown;
    try {
      input = JSON.parse(item.arguments);
    } catch {
      throw new Error("OpenAI returned invalid tool arguments.");
    }
    if (!isRecord(input)) throw new Error("OpenAI returned invalid tool arguments.");
    calls.push({ callId: item.call_id, name: item.name, input });
  }

  return { text, output, calls };
}

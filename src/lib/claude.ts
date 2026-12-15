import Anthropic from "@anthropic-ai/sdk";

export const DEFAULT_CLAUDE_MODEL = "claude-opus-5-5";

// Models that accept server-side refusal fallbacks.
const FALLBACK_MODELS = new Set([
  "claude-fable-5-2",
  "claude-fable-5-1",
  "claude-opus-5-5",
  "claude-opus-5",
  "claude-sonnet-5-5",
]);

export function claudeModel() {
  return process.env.ANTHROPIC_MODEL?.trim() || DEFAULT_CLAUDE_MODEL;
}

export function createClaudeClient(apiKey: string, timeoutMs: number) {
  return new Anthropic({ apiKey, timeout: timeoutMs, maxRetries: 1 });
}

/** Request fields that turn on server-side fallback when a model declines. */
export function fallbackParams(model: string) {
  return FALLBACK_MODELS.has(model)
    ? { betas: ["server-side-fallback-2026-07-01"], fallbacks: "default" as const }
    : {};
}

/** Maps an SDK error to a user-facing message and HTTP status, or null if it is not an API error. */
export function describeClaudeError(error: unknown): { message: string; status: number } | null {
  const name = "Claude";
  if (error instanceof Anthropic.APIConnectionTimeoutError) {
    return { message: `${name} took too long to respond. Please retry.`, status: 502 };
  }
  if (error instanceof Anthropic.APIConnectionError) {
    return { message: `Could not connect to ${name}. Check the server connection and try again.`, status: 502 };
  }
  if (error instanceof Anthropic.APIError) {
    const status = error.status ?? 502;
    console.error("[claude] API error", { status, requestId: error.requestID });
    let message: string;
    if (status === 400 && /credit balance/i.test(error.message)) {
      message = "The Anthropic API account has no credits. A Claude.ai subscription does not include API usage; add API credits at platform.claude.com → Plans & Billing, then retry.";
    } else if (status === 401 || status === 403) {
      message = `${name} rejected the API key (HTTP ${status}). Check ANTHROPIC_API_KEY.`;
    } else if (status === 404) {
      message = `${name} could not find the configured model (HTTP 404). Check ANTHROPIC_MODEL.`;
    } else if (status === 429) {
      message = `${name} is rate limited right now (HTTP 429). Wait a moment and retry.`;
    } else if (status >= 500) {
      message = `${name} is temporarily unavailable (HTTP ${status}). Please try again shortly.`;
    } else {
      message = `${name} rejected the request (HTTP ${status}). Try rephrasing or retry.`;
    }
    return { message, status: status === 429 ? 429 : status >= 500 ? 503 : 502 };
  }
  return null;
}

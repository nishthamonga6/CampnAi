export type AIProvider = "openai" | "anthropic" | "gemini";

type AIConfiguration =
  | { status: "ready"; provider: AIProvider; apiKey: string }
  | { status: "invalid-provider" }
  | { status: "missing-api-key"; variable: string | null };

export function getAIConfiguration(): AIConfiguration {
  const configuredProvider = process.env.AI_PROVIDER?.trim().toLowerCase();
  let provider: AIProvider;

  if (configuredProvider) {
    if (configuredProvider === "claude") {
      provider = "anthropic";
    } else if (configuredProvider === "google") {
      provider = "gemini";
    } else if (
      configuredProvider === "openai" ||
      configuredProvider === "anthropic" ||
      configuredProvider === "gemini"
    ) {
      provider = configuredProvider;
    } else {
      return { status: "invalid-provider" };
    }
  } else if (process.env.ANTHROPIC_API_KEY?.trim()) {
    provider = "anthropic";
  } else if (process.env.OPENAI_API_KEY?.trim()) {
    provider = "openai";
  } else if (
    process.env.GEMINI_API_KEY?.trim() ||
    process.env.GOOGLE_API_KEY?.trim()
  ) {
    provider = "gemini";
  } else {
    return { status: "missing-api-key", variable: null };
  }

  const variable =
    provider === "openai"
      ? "OPENAI_API_KEY"
      : provider === "anthropic"
        ? "ANTHROPIC_API_KEY"
        : "GEMINI_API_KEY or GOOGLE_API_KEY";
  const apiKey =
    provider === "openai"
      ? process.env.OPENAI_API_KEY?.trim()
      : provider === "anthropic"
        ? process.env.ANTHROPIC_API_KEY?.trim()
        : process.env.GEMINI_API_KEY?.trim() ||
          process.env.GOOGLE_API_KEY?.trim();
  if (!apiKey) {
    return { status: "missing-api-key", variable };
  }

  return { status: "ready", provider, apiKey };
}

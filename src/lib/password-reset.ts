import "server-only";
import { createHmac, randomInt, timingSafeEqual } from "node:crypto";

export const RESET_CODE_LIFETIME_MS = 15 * 60 * 1000;
export const RESET_RESEND_AFTER_MS = 60 * 1000;
export const MAX_RESET_ATTEMPTS = 5;

export class EmailNotConfiguredError extends Error {
  constructor() {
    super("Password reset email is not set up yet. Ask the CampnAi admin to add RESEND_API_KEY and CAMPNAI_EMAIL_FROM.");
    this.name = "EmailNotConfiguredError";
  }
}

export function isResetEmailConfigured() {
  return !!process.env.RESEND_API_KEY?.trim() && !!process.env.CAMPNAI_EMAIL_FROM?.trim();
}

export function createResetCode() {
  return String(randomInt(0, 1_000_000)).padStart(6, "0");
}

/** Keyed hash, so a leaked database copy does not reveal codes by trying all million. */
export function hashResetCode(email: string, code: string) {
  const secret = process.env.CAMPNAI_SESSION_SECRET;
  if (!secret) throw new Error("CAMPNAI_SESSION_SECRET is not configured.");
  return createHmac("sha256", secret).update(`reset\n${email}\n${code}`).digest("hex");
}

export function resetCodeMatches(email: string, code: string, expectedHash: string) {
  const actual = Buffer.from(hashResetCode(email, code), "hex");
  const expected = Buffer.from(expectedHash, "hex");
  return actual.length === expected.length && timingSafeEqual(actual, expected);
}

export async function sendResetCodeEmail(email: string, code: string) {
  const apiKey = process.env.RESEND_API_KEY?.trim();
  const from = process.env.CAMPNAI_EMAIL_FROM?.trim();
  if (!apiKey || !from) throw new EmailNotConfiguredError();
  // RESEND_API_URL is only for pointing tests at a local stand-in.
  const response = await fetch(process.env.RESEND_API_URL?.trim() || "https://api.resend.com/emails", {
    method: "POST",
    headers: { Authorization: `Bearer ${apiKey}`, "Content-Type": "application/json" },
    body: JSON.stringify({
      from,
      to: [email],
      subject: `Your CampnAi password reset code: ${code}`,
      text: `Your CampnAi password reset code is ${code}.\n\nIt expires in 15 minutes. If you did not ask to reset your password, you can ignore this email.`,
      html: `<p>Your CampnAi password reset code is:</p><p style="font-size:28px;font-weight:700;letter-spacing:6px">${code}</p><p>It expires in 15 minutes. If you did not ask to reset your password, you can ignore this email.</p>`,
    }),
    signal: AbortSignal.timeout(10_000),
    cache: "no-store",
  });
  if (!response.ok) {
    const failure = (await response.json().catch(() => ({}))) as { message?: unknown; name?: unknown };
    const reason = typeof failure.message === "string" ? failure.message : "";
    console.error("[auth/forgot] email provider rejected the request", { status: response.status, name: failure.name, reason });
    throw new ResetEmailError(explainEmailFailure(response.status, reason));
  }
}

/** The email provider refused a reset email; the message says what to fix. */
export class ResetEmailError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "ResetEmailError";
  }
}

function explainEmailFailure(status: number, reason: string) {
  if (/domain is not verified/i.test(reason)) {
    const domain = /The (\S+) domain is not verified/i.exec(reason)?.[1] ?? "the sender";
    return `Reset emails can't be sent yet: ${domain} isn't verified in Resend. Ask the CampnAi admin to verify it at resend.com/domains.`;
  }
  if (/only send testing emails to your own email/i.test(reason)) {
    return "Reset emails can't be sent yet: Resend's test sender only delivers to the Resend account owner. Ask the CampnAi admin to verify the campnai.com domain in Resend.";
  }
  if (status === 401 || status === 403) {
    return "Reset emails can't be sent: the Resend API key was refused. Ask the CampnAi admin to check RESEND_API_KEY.";
  }
  if (status === 422 && /from/i.test(reason)) {
    return "Reset emails can't be sent: CAMPNAI_EMAIL_FROM is not a valid sender. Use the form: CampnAi <no-reply@campnai.com>.";
  }
  if (status === 429) return "Too many emails were sent just now. Try again in a minute.";
  return "The reset email could not be sent. Try again in a few minutes.";
}

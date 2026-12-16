import { NextResponse } from "next/server";
import { getTeamSession } from "@/lib/auth";

export const runtime = "nodejs";
export const maxDuration = 60;

const MAX_BYTES = 10 * 1024 * 1024;
const TIMEOUT_MS = 45_000;

/**
 * Builds the Excel export address for a Google Sheets link. Only the
 * spreadsheet id is taken from the user's text; the host is fixed, so this
 * route can only ever download from Google Sheets.
 */
function exportUrl(link: string): string | null {
  let url: URL;
  try {
    url = new URL(link.trim());
  } catch {
    return null;
  }
  if (url.protocol !== "https:" || url.hostname !== "docs.google.com") return null;
  const published = /^\/spreadsheets\/d\/e\/([\w-]{20,})\//.exec(url.pathname);
  if (published) return `https://docs.google.com/spreadsheets/d/e/${published[1]}/pub?output=xlsx`;
  const regular = /^\/spreadsheets\/d\/([\w-]{20,})/.exec(url.pathname);
  if (regular) return `https://docs.google.com/spreadsheets/d/${regular[1]}/export?format=xlsx`;
  return null;
}

function fileNameFrom(disposition: string | null): string {
  if (disposition) {
    const encoded = /filename\*=UTF-8''([^;]+)/i.exec(disposition);
    if (encoded) {
      try {
        return decodeURIComponent(encoded[1]);
      } catch {
        // fall through to the plain filename
      }
    }
    const plain = /filename="([^"]+)"/i.exec(disposition);
    if (plain) return plain[1];
  }
  return "Google Sheet.xlsx";
}

function fail(error: string, status: number) {
  return NextResponse.json({ error }, { status });
}

export async function POST(request: Request) {
  const session = await getTeamSession();
  if (!session) return fail("Sign in to import a Google Sheet.", 401);

  let link = "";
  try {
    const body = (await request.json()) as { url?: unknown };
    link = typeof body.url === "string" ? body.url.slice(0, 2000) : "";
  } catch {
    return fail("Send the Google Sheets link.", 400);
  }
  const target = exportUrl(link);
  if (!target) {
    return fail("Paste a Google Sheets link that starts with https://docs.google.com/spreadsheets/d/…", 400);
  }

  let response: Response;
  try {
    response = await fetch(target, { redirect: "follow", cache: "no-store", signal: AbortSignal.timeout(TIMEOUT_MS) });
  } catch {
    return fail("Could not reach Google Sheets. Check the link and try again.", 502);
  }

  const notShared =
    "Google did not share this spreadsheet. In Google Sheets click Share → General access → “Anyone with the link” (Viewer), then try again. Or use File → Download → Microsoft Excel (.xlsx) and upload that file.";
  if (response.status === 401 || response.status === 403 || response.status === 404) {
    await response.body?.cancel().catch(() => {});
    return fail(notShared, 400);
  }
  if (!response.ok) {
    await response.body?.cancel().catch(() => {});
    return fail(`Google Sheets returned an error (HTTP ${response.status}). Try again in a moment.`, 502);
  }
  // A private sheet answers with a sign-in page instead of the file.
  if ((response.headers.get("content-type") ?? "").includes("text/html")) {
    await response.body?.cancel().catch(() => {});
    return fail(notShared, 400);
  }
  if (Number(response.headers.get("content-length") ?? 0) > MAX_BYTES) {
    await response.body?.cancel().catch(() => {});
    return fail("This spreadsheet is larger than 10 MB. Remove unused tabs or rows and try again.", 413);
  }

  const reader = response.body?.getReader();
  if (!reader) return fail("Google Sheets sent an empty file.", 502);
  const chunks: Uint8Array[] = [];
  let size = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    size += value.byteLength;
    if (size > MAX_BYTES) {
      await reader.cancel().catch(() => {});
      return fail("This spreadsheet is larger than 10 MB. Remove unused tabs or rows and try again.", 413);
    }
    chunks.push(value);
  }
  const bytes = Buffer.concat(chunks);
  // .xlsx files are zip archives and start with "PK".
  if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) return fail(notShared, 400);

  let name = fileNameFrom(response.headers.get("content-disposition")).replace(/[\r\n"]/g, "").slice(0, 120);
  if (!name.toLowerCase().endsWith(".xlsx")) name = `${name}.xlsx`;
  return new NextResponse(bytes, {
    headers: {
      "Cache-Control": "no-store",
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "X-File-Name": encodeURIComponent(name),
    },
  });
}

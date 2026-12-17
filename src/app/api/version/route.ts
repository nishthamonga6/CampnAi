import { NextResponse } from "next/server";
import { appVersion } from "@/lib/app-version";

export function GET() {
  return NextResponse.json({ version: appVersion() }, { headers: { "Cache-Control": "no-store" } });
}

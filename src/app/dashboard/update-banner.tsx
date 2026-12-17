"use client";

import { useEffect, useState } from "react";

const CHECK_EVERY_MS = 5 * 60 * 1000;

/**
 * A tab keeps running the code it first loaded. When a newer deployment is
 * live, offer a reload so nobody keeps working in an outdated page.
 */
export function UpdateBanner({ version }: { version: string }) {
  const [outdated, setOutdated] = useState(false);

  useEffect(() => {
    if (version === "dev") return;
    let stopped = false;
    const check = async () => {
      try {
        const response = await fetch("/api/version", { cache: "no-store" });
        const result = (await response.json()) as { version?: unknown };
        if (!stopped && typeof result.version === "string" && result.version !== "dev" && result.version !== version) {
          setOutdated(true);
        }
      } catch {
        // Offline or a passing error: try again at the next check.
      }
    };
    const timer = setInterval(() => void check(), CHECK_EVERY_MS);
    const onFocus = () => void check();
    window.addEventListener("focus", onFocus);
    return () => {
      stopped = true;
      clearInterval(timer);
      window.removeEventListener("focus", onFocus);
    };
  }, [version]);

  if (!outdated) return null;
  return (
    <div className="update-banner" role="status">
      <span>A new version of CampnAi is available.</span>
      <button type="button" onClick={() => window.location.reload()}>Reload</button>
    </div>
  );
}

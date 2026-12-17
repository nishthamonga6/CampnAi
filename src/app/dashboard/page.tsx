import type { Metadata } from "next";
import { redirect } from "next/navigation";
import { getAIConfiguration } from "@/lib/ai-config";
import { isTeamAccount, teamAccountEmail } from "@/lib/account-auth";
import { appVersion } from "@/lib/app-version";
import { getTeamSession } from "@/lib/auth";
import DashboardClient from "./dashboard-client";
import { UpdateBanner } from "./update-banner";

export const metadata: Metadata = {
  title: "Dashboard — CampnAi",
  description: "Upload and search your team's CampnAi CSV data.",
};

export default async function DashboardPage() {
  const session = await getTeamSession();
  if (!session) {
    redirect("/");
  }

  const aiConfiguration = getAIConfiguration();
  const aiProvider =
    aiConfiguration.status === "ready" ? aiConfiguration.provider : null;

  return (
    <>
      <UpdateBanner version={appVersion()} />
      <DashboardClient email={session.email} aiProvider={aiProvider} isTeamAccount={isTeamAccount(session.email)} teamEmail={teamAccountEmail()} />
    </>
  );
}

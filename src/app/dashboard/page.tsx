import type { Metadata } from "next";
import { redirect } from "next/navigation";
import { getAIConfiguration } from "@/lib/ai-config";
import { isTeamAccount } from "@/lib/account-auth";
import { getTeamSession } from "@/lib/auth";
import DashboardClient from "./dashboard-client";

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

  return <DashboardClient email={session.email} aiProvider={aiProvider} isTeamAccount={isTeamAccount(session.email)} />;
}

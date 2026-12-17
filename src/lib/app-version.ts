/** Identifies the running deployment, so open tabs can notice a newer one. "dev" locally. */
export function appVersion() {
  return process.env.VERCEL_DEPLOYMENT_ID || process.env.VERCEL_GIT_COMMIT_SHA || "dev";
}

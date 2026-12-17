/** Shown straight away while the dashboard opens, e.g. right after signing in. */
export default function DashboardLoading() {
  return (
    <div className="dashboard-loading" role="status" aria-live="polite">
      <span className="dashboard-loading-spinner" aria-hidden="true" />
      <p>Opening your dashboard…</p>
    </div>
  );
}

# Project memory

## Product intent & audience

- Excel-driven work-order/jobcard management app (IM4, Jobcard, Realisasi JO, Time Off master files) for shipyard/maintenance roles: Admin Rendal, Kabiro, and other operational users.
- Multi-user shared data synced via Supabase so all users see the same data from any device.
- Users upload master Excel files; app tracks Rev, Release, Tipe pekerjaan, Work Order exclusions, Work Order Subkon history, custom Drawing Numbers (Number/Name/description), outsourced personnel, imported Jobcards, Subkon overtime data (cache), and timesheet sync.

## Brand personality & voice

- Error and status messaging is user-facing in Indonesian, framed to reassure users (e.g., clarify that "Failed to fetch" is a network issue, not a file problem). Keep that tone for future errors.

## Visual design & UX direction

- Built with Vite + React, JSX, Tailwind CSS, Lucide React icons; no extra UI/icon packages (per `.bolt/prompt`).
- Modules imported via `@/` alias (`src/`).
- KPI Dashboard uses lazy loading (deferred load on open, also from the Rendal page) so slow data fetching doesn't block the rest of the app.

## Decisions, constraints & rationale

- Backend: Supabase (Postgres + Storage). Table `app_kv` is the shared key-value store for app state; Supabase Storage bucket `master-files` (write-permitted) holds uploaded Excel master files.
- Master-file upload to Storage has one automatic retry on transient network failure; error messages distinguish connectivity issues from file/validation problems.
- Verified and treated as correct (do not re-debug without new evidence): Supabase URL/key config, bucket existence and policies, database connectivity. Transient "Failed to fetch" during upload was diagnosed as browser-side network interruption (intranet/VPN/temporary outage), not app misconfiguration.
- Writes to shared state auto-persist to Supabase on change; app pulls latest on open.
- KPI dashboard performance optimizations: deferred (lazy) loading of the KPI Dashboard page; jobcard fetches reduced to only needed columns; master-data cache extended to 24 hours; timesheet data loaded in the background rather than blocking render. First-ever open still requires full master load; subsequent opens are fast.
- A broken JSX block in `src/pages/KpiDashboardPage.tsx` (around a `typeDrawing` badge/select) and a missing timesheet-sync import were fixed; typecheck and build now pass.

## Open questions & assumptions

- Assumed "Failed to fetch" occurred in the Bolt preview environment; unverified on other networks/devices.
- No offline mode — a stable connection is assumed; retry covers only momentary drops.
- 24-hour master-data cache means stale data up to a day is accepted; flag to user if fresher data is needed.
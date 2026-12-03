# Project memory

## Product intent & audience

- Excel-driven work-order/jobcard management app (IM4, Jobcard, Realisasi JO, Time Off master files) for shipyard/maintenance roles: Admin Rendal, Kabiro, and other operational users.
- Multi-user shared data: state that was previously browser-local is now synced via Supabase so all users see the same data from any device.
- Users upload master Excel files; app tracks Rev, Release, Tipe pekerjaan, Work Order exclusions, Work Order Subkon history, custom Drawing Numbers (Number/Name/description), outsourced personnel, imported Jobcards, and Subkon overtime data (cache).

## Brand personality & voice

- Error and status messaging is user-facing in Indonesian, framed to reassure users (e.g., clarify that "Failed to fetch" is a network issue, not a file problem). Keep that tone for future errors.

## Visual design & UX direction

- Built with Vite + React, JSX, Tailwind CSS, Lucide React icons; no extra UI/icon packages (per `.bolt/prompt`).
- Modules imported via `@/` alias (`src/`).

## Decisions, constraints & rationale

- Backend: Supabase (Postgres + Storage). Table `app_kv` is the shared key-value store for app state; Supabase Storage bucket `master-files` (write-permitted) holds uploaded Excel master files.
- Master-file upload to Storage has one automatic retry on transient network failure; error messages were made clearer to distinguish connectivity issues from file/validation problems.
- Verified and treated as correct (do not re-debug without new evidence): Supabase URL/key config, bucket existence and policies, database connectivity. Transient "Failed to fetch" during upload was diagnosed as browser-side network interruption (intranet/VPN/temporary outage), not app misconfiguration.
- Writes to shared state auto-persist to Supabase on change; app pulls latest on open.

## Open questions & assumptions

- Assumed "Failed to fetch" occurred in the Bolt preview environment; unverified on other networks/devices.
- No offline mode — a stable connection is assumed; retry covers only momentary drops.
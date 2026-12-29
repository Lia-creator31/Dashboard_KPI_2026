# Project memory

## Product intent & audience

- Excel-driven work-order/jobcard management app (IM4, Jobcard, Realisasi JO, Time Off master files) for shipyard/maintenance roles: Admin Rendal, Kabiro, and other operational users.
- Multi-user shared data synced via Supabase so all users see the same data from any device.
- Users upload master Excel files; app tracks Rev, Release, Tipe pekerjaan, Work Order exclusions, Work Order Subkon history, custom Drawing Numbers (Number/Name/description), outsourced personnel, imported Jobcards, Subkon overtime data (cache), and timesheet sync.
- KPI Dashboard module has a role-based "Final" (lock) workflow: Rendal can lock the whole dashboard; Kabiro can lock only their own biro (and per-biro locks at biro/individu levels).

## Brand personality & voice

- Error and status messaging is user-facing in Indonesian, framed to reassure users (e.g., clarify that "Failed to fetch" is a network issue, not a file problem). Keep that tone for future errors.

## Visual design & UX direction

- Built with Vite + React, JSX, Tailwind CSS, Lucide React icons; no extra UI/icon packages (per `.bolt/prompt`).
- Modules imported via `@/` alias (`src/`).
- KPI Dashboard uses lazy loading (deferred load on open, also from the Rendal page) so slow data fetching doesn't block the rest of the app.
- Lock UX pattern: once Final is active, editable inputs (Score, Release Finish, Type, Hold) render as plain text, Aksi columns disappear, and header buttons switch to red "FINAL (Terkunci)" state; destructive state changes use `window.confirm` dialogs.

## Decisions, constraints & rationale

- Backend: Supabase (Postgres + Storage). Table `app_kv` is the shared key-value store for app state; Supabase Storage bucket `master-files` (write-permitted) holds uploaded Excel master files.
- Master-file upload to Storage has one automatic retry on transient network failure; error messages distinguish connectivity issues from file/validation problems.
- Verified and treated as correct (do not re-debug without new evidence): Supabase URL/key config, bucket existence and policies, database connectivity. Transient "Failed to fetch" during upload was diagnosed as browser-side network interruption (intranet/VPN/temporary outage), not app misconfiguration.
- Writes to shared state auto-persist to Supabase on change; app pulls latest on open.
- KPI performance optimizations: deferred (lazy) loading of the KPI Dashboard page; jobcard fetches reduced to only needed columns; master-data cache extended to 24 hours; timesheet data loaded in background. First-ever open still requires full master load; subsequent opens are fast.
- Fixed JSX block in `src/pages/KpiDashboardPage.tsx` (typeDrawing badge/select) and missing timesheet-sync import; typecheck and build pass. `KpiDashboardPage copy.tsx` is an unused stale copy — do not edit it.
- Final-lock mechanism (KpiDashboardPage.tsx): lock state stored as JSON in localStorage (key `kpi_final_lock_v1`; Kabiro via `kpi_final_lock`-style keys) and persisted to Storage as `kpi_final_lock.json` (Rendal) plus a separate Kabiro locks file. Flow: constants at top of file (~lines 32–35); state init ~1351–1364; edit permission via `canEditBiro` (~1429–1444) which returns false for everyone once `isFinalLocked`; cross-user sync via `refreshLockStatesFromStorage` (~1446–1486) fetching lock files from Storage plus a `storage` event listener for cross-tab sync; Rendal toggle handler `handleToggleFinalLock` (~2182–2206); Kabiro lock `handleLockKabiro` (~2208–2255) which re-reads latest Kabiro locks before writing to avoid overwriting other Kabiro finals. Buttons: header Final Rendal ~2475–2493, Final Kabiro ~2494–2522, biro-level "Final Biro Ini" ~2846–2871, individu-level badge ~3358–3366.
- Auth note: no passwords/keys stored in app code; Supabase client config kept in secure project config (do not inline secrets).

## Open questions & assumptions

- Assumed "Failed to fetch" occurred in the Bolt preview environment; unverified on other networks/devices.
- No offline mode — a stable connection is assumed; retry covers only momentary drops.
- 24-hour master-data cache means stale data up to a day is accepted; flag to user if fresher data is needed.
- Final-lock state relies on localStorage cache + Storage files; race conditions between simultaneous lock writes (especially two Kabiro locking at once) are mitigated by read-before-write but not fully transactional.
- Lock-file line numbers in KpiDashboardPage.tsx are as of current code version and may drift with future edits.
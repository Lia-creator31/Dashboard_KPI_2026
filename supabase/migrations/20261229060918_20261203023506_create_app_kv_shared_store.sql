/*
# Create app_kv shared key-value store

1. New Tables
- `app_kv`
- `key` (text, primary key) — logical name of a shared dataset, e.g. 'task_release_map', 'subcon_wo_history_v1'.
- `value` (jsonb, not null) — the shared payload (objects/maps/arrays previously kept only in each browser's localStorage).
- `updated_at` (timestamptz, default now()) — last write time, for diagnostics.

2. Purpose
Several app datasets (work-order revision/release/type/exclusion marks, subkon work-order history,
custom drawing numbers, drawing names, subkon descriptions, subcon members, imported jobcard IDs,
overtime cache) were previously persisted only in localStorage, so they never synced between users
or devices. This table stores them centrally; the browser keeps a local cache copy for instant reads.

3. Security
- Enable RLS on `app_kv`.
- The app has no Supabase sign-in (login is NIP-based against a personnel master), so the whole
  browser audience is `anon` (plus `authenticated` for future use). Data is intentionally shared
  across all users of this internal tool, so policies allow read/write to `anon, authenticated`.
- Grant SELECT, INSERT, UPDATE, DELETE on `app_kv` to `anon, authenticated` (writes are upserts;
  DELETE is used when a dataset key is removed).
*/

CREATE TABLE IF NOT EXISTS app_kv (
  key text PRIMARY KEY,
  value jsonb NOT NULL,
  updated_at timestamptz NOT NULL DEFAULT now()
);

ALTER TABLE app_kv ENABLE ROW LEVEL SECURITY;

GRANT SELECT, INSERT, UPDATE, DELETE ON app_kv TO anon, authenticated;

DROP POLICY IF EXISTS "anon_select_app_kv" ON app_kv;
CREATE POLICY "anon_select_app_kv" ON app_kv FOR SELECT
TO anon, authenticated USING (true);

DROP POLICY IF EXISTS "anon_insert_app_kv" ON app_kv;
CREATE POLICY "anon_insert_app_kv" ON app_kv FOR INSERT
TO anon, authenticated WITH CHECK (true);

DROP POLICY IF EXISTS "anon_update_app_kv" ON app_kv;
CREATE POLICY "anon_update_app_kv" ON app_kv FOR UPDATE
TO anon, authenticated USING (true) WITH CHECK (true);

DROP POLICY IF EXISTS "anon_delete_app_kv" ON app_kv;
CREATE POLICY "anon_delete_app_kv" ON app_kv FOR DELETE
TO anon, authenticated USING (true);

NOTIFY pgrst, 'reload schema';

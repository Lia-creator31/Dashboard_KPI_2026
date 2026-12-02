ALTER TABLE job_cards
  ADD COLUMN IF NOT EXISTS rev text DEFAULT '0',
  ADD COLUMN IF NOT EXISTS release text DEFAULT '',
  ADD COLUMN IF NOT EXISTS release_finish text DEFAULT '',
  ADD COLUMN IF NOT EXISTS type text DEFAULT 'Drawing',
  ADD COLUMN IF NOT EXISTS score numeric,
  ADD COLUMN IF NOT EXISTS deskripsi text DEFAULT '';

NOTIFY pgrst, 'reload schema';
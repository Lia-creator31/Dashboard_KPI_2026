-- Tambahkan seluruh kolom tambahan pada tabel job_cards agar tersimpan permanen di database Supabase
-- (bukan hanya di localStorage browser localhost)
ALTER TABLE job_cards
  ADD COLUMN IF NOT EXISTS rev text DEFAULT '0',
  ADD COLUMN IF NOT EXISTS release text DEFAULT '',
  ADD COLUMN IF NOT EXISTS type text DEFAULT 'Drawing',
  ADD COLUMN IF NOT EXISTS score numeric,
  ADD COLUMN IF NOT EXISTS deskripsi text DEFAULT '';

-- Segarkan cache skema PostgREST Supabase agar kolom baru langsung terbaca API
NOTIFY pgrst, 'reload schema';

-- Tambahkan kolom release_finish pada tabel job_cards untuk menghitung Real JO (1 hari kerja = 8 jam)
ALTER TABLE job_cards
  ADD COLUMN IF NOT EXISTS release_finish text DEFAULT '';

-- Segarkan cache skema PostgREST Supabase agar kolom baru langsung terbaca API
NOTIFY pgrst, 'reload schema';

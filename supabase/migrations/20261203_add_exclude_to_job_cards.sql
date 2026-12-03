-- Tambahkan kolom is_excluded dan exclude_comment pada tabel job_cards
-- untuk menandai jobcard yang dikecualikan (tidak ikut dihitung di rumus KPI) beserta alasannya
ALTER TABLE job_cards
  ADD COLUMN IF NOT EXISTS is_excluded boolean DEFAULT false,
  ADD COLUMN IF NOT EXISTS exclude_comment text DEFAULT '';

NOTIFY pgrst, 'reload schema';

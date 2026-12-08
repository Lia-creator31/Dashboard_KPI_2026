-- Tambahkan kolom hold_score pada tabel job_cards untuk menyimpan nilai progress/score saat jobcard di-Hold
ALTER TABLE job_cards
  ADD COLUMN IF NOT EXISTS hold_score numeric;

NOTIFY pgrst, 'reload schema';

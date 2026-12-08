ALTER TABLE job_cards
  ADD COLUMN IF NOT EXISTS hold_score numeric;

NOTIFY pgrst, 'reload schema';
ALTER TABLE public.sales_reps ADD COLUMN IF NOT EXISTS rep_status TEXT;
NOTIFY pgrst, 'reload schema';

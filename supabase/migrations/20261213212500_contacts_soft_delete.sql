ALTER TABLE public.contacts
  ADD COLUMN IF NOT EXISTS is_deleted boolean NOT NULL DEFAULT false;

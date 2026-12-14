ALTER TABLE public.messages
  ADD COLUMN IF NOT EXISTS scheduled_for timestamptz;

ALTER TABLE public.messages
  ADD COLUMN IF NOT EXISTS scheduled_cancelled boolean NOT NULL DEFAULT false;

ALTER TABLE public.group_messages
  ADD COLUMN IF NOT EXISTS scheduled_for timestamptz;

ALTER TABLE public.group_messages
  ADD COLUMN IF NOT EXISTS scheduled_cancelled boolean NOT NULL DEFAULT false;

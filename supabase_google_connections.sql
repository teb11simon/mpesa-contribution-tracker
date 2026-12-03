-- ============================================================
-- Google Drive connections (run once in the Supabase SQL Editor)
-- Stores each user's Google refresh token so they stay connected across logins.
-- RLS is enabled with no policies: only the service-role key (used by the app
-- server) can read or write this table. Ordinary users cannot.
-- ============================================================
CREATE TABLE IF NOT EXISTS public.google_connections (
    user_id       uuid PRIMARY KEY REFERENCES auth.users(id) ON DELETE CASCADE,
    refresh_token text NOT NULL,
    updated_at    timestamptz NOT NULL DEFAULT now()
);

ALTER TABLE public.google_connections ENABLE ROW LEVEL SECURITY;

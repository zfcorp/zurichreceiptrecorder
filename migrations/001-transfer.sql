-- Additive. Apply after the existing base schema. No changes to existing file links or permissions.
BEGIN;
ALTER TABLE public.receipts ADD COLUMN IF NOT EXISTS revision INTEGER NOT NULL DEFAULT 0;
CREATE TABLE IF NOT EXISTS public.upload_sessions (
  id TEXT PRIMARY KEY,
  user_id BIGINT NOT NULL,
  kind TEXT NOT NULL,
  expires_at BIGINT NOT NULL,
  details TEXT NOT NULL,
  state TEXT NOT NULL DEFAULT 'pending'
);
CREATE TABLE IF NOT EXISTS public.file_removals (
  id TEXT PRIMARY KEY,
  file_id TEXT NOT NULL,
  drive_id TEXT,
  account_email TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS public.submissions (
  request_key TEXT PRIMARY KEY,
  fingerprint TEXT NOT NULL,
  record_id BIGINT,
  created_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
);
ALTER TABLE public.upload_sessions ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.file_removals ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.submissions ENABLE ROW LEVEL SECURITY;
COMMIT;

-- Run outside a transaction. Nonunique to preserve historical records, including any duplicates.
CREATE INDEX CONCURRENTLY IF NOT EXISTS receipts_file_lookup_idx ON public.receipts(onedrive_file_id)
  WHERE onedrive_file_id IS NOT NULL;
CREATE INDEX CONCURRENTLY IF NOT EXISTS visitation_file_lookup_idx ON public.client_visitation_attachments(file_id);

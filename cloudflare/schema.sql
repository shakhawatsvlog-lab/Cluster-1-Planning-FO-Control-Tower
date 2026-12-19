-- ============================================================================
-- Alex Apparels — Cluster 1 Planning & FO Control Tower (Cloudflare D1 Schema)
-- Apply locally:  npx wrangler d1 execute alex-control-tower-db --local --file=cloudflare/schema.sql
-- Apply remotely: npx wrangler d1 execute alex-control-tower-db --remote --file=cloudflare/schema.sql
-- ============================================================================

-- Primary workspace singleton document (records, meta, reminders, cuttingSheetSync, siteConfig, adminAuth)
CREATE TABLE IF NOT EXISTS workspace_state (
  id TEXT PRIMARY KEY,
  data_json TEXT NOT NULL,
  updated_at TEXT NOT NULL
);

-- Rolling safety backups created before destructive workspace updates or restores
CREATE TABLE IF NOT EXISTS workspace_backups (
  id TEXT PRIMARY KEY,
  reason TEXT NOT NULL,
  payload_json TEXT NOT NULL,
  created_at TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_workspace_backups_created
  ON workspace_backups (created_at DESC);

-- One-time 6-digit OTP verification state for Admin password changes
CREATE TABLE IF NOT EXISTS admin_otp (
  id INTEGER PRIMARY KEY CHECK (id = 1),
  code_hash TEXT NOT NULL,
  salt TEXT NOT NULL,
  expires_at INTEGER NOT NULL,
  attempts INTEGER NOT NULL DEFAULT 0,
  target_email TEXT NOT NULL
);

-- Persisted session revocation list so logout stays enforced across Worker isolates
CREATE TABLE IF NOT EXISTS revoked_sessions (
  sid TEXT PRIMARY KEY,
  expires_at INTEGER NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_revoked_sessions_exp
  ON revoked_sessions (expires_at);

-- Persistent login brute-force lockout state per client IP
CREATE TABLE IF NOT EXISTS login_attempts (
  ip TEXT PRIMARY KEY,
  failures INTEGER NOT NULL DEFAULT 0,
  window_start INTEGER NOT NULL,
  locked_until INTEGER NOT NULL DEFAULT 0
);

-- Persistent sliding-window rate limit buckets
CREATE TABLE IF NOT EXISTS rate_limits (
  bucket_key TEXT PRIMARY KEY,
  count INTEGER NOT NULL DEFAULT 0,
  reset_at INTEGER NOT NULL
);

-- Independent FO Followup — Trims & Accessories Tracking table
CREATE TABLE IF NOT EXISTS fo_followup (
  id TEXT PRIMARY KEY,
  source_key TEXT NOT NULL UNIQUE,
  source_record_id TEXT,
  factory TEXT NOT NULL,
  line TEXT NOT NULL DEFAULT '',
  pg_number TEXT NOT NULL DEFAULT '—',
  style TEXT NOT NULL,
  issue_qty INTEGER,
  order_stage TEXT NOT NULL DEFAULT 'Upcoming' CHECK (order_stage IN ('Running', 'Upcoming')),
  fo_date_needed_iso TEXT,
  category TEXT NOT NULL DEFAULT 'Production Trims / Accessories'
    CHECK (category IN ('Production Trims / Accessories', 'Packing Trims')),
  material_status TEXT NOT NULL DEFAULT 'Not Received'
    CHECK (material_status IN ('Not Received', 'Partially Received', 'Fully Received')),
  material_received_date TEXT,
  material_remarks TEXT NOT NULL DEFAULT '',
  fo_release_status TEXT NOT NULL DEFAULT 'Not Released'
    CHECK (fo_release_status IN ('Not Released', 'Partially Released', 'Fully Released')),
  fo_release_date TEXT,
  merchandiser_remarks TEXT NOT NULL DEFAULT '',
  general_remarks TEXT NOT NULL DEFAULT '',
  added_at_iso TEXT NOT NULL,
  updated_at_iso TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_fo_followup_factory
  ON fo_followup (factory);

CREATE INDEX IF NOT EXISTS idx_fo_followup_category
  ON fo_followup (category);

CREATE INDEX IF NOT EXISTS idx_fo_followup_material_status
  ON fo_followup (material_status);

CREATE INDEX IF NOT EXISTS idx_fo_followup_release_status
  ON fo_followup (fo_release_status);

CREATE INDEX IF NOT EXISTS idx_fo_followup_updated
  ON fo_followup (updated_at_iso DESC);

-- ============================================================================
-- Migration 0002: FO Followup — Trims & Accessories Tracking
-- Apply locally:  npx wrangler d1 execute alex-control-tower-db --local --file=cloudflare/migrations/0002_fo_followup.sql
-- Apply remotely: npx wrangler d1 execute alex-control-tower-db --remote --file=cloudflare/migrations/0002_fo_followup.sql
-- ============================================================================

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

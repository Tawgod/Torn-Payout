-- Proposed additive migration for existing Payout archive PostgreSQL.
-- Not part of auto-applied schema.sql; deploy only after disposable PG tests.
-- Draft-only history: no approved financial obligations, no raw attack payloads.
CREATE TABLE IF NOT EXISTS payout_native_draft_revisions (
  environment_id TEXT NOT NULL,
  family_id TEXT NOT NULL,
  guild_id BIGINT NOT NULL,
  faction_id BIGINT NOT NULL,
  registry_revision TEXT NOT NULL,
  report_key TEXT NOT NULL,
  revision INTEGER NOT NULL CHECK (revision > 0),
  actor_id BIGINT NOT NULL,
  saved_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  snapshot JSONB NOT NULL CHECK (snapshot->>'state' = 'draft'),
  PRIMARY KEY (environment_id,family_id,guild_id,faction_id,registry_revision,report_key,revision)
);
-- No UPDATE/DELETE path in the repository. Grant only scoped runtime access
-- after approval; actual DB role/retention policy remains a release gate.

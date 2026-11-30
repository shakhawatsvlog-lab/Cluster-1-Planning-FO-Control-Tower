import type { DailyCuttingEntry, FactoryName, MasterPlanMeta, PlanningRecord } from '../shared/plannerTypes.ts';
import type {
  CuttingSheetLinkRole,
  CuttingSheetLinkScope,
  CuttingSheetSyncConfig,
  CuttingSheetSyncLog,
  NormalizedProductionRow,
  SheetValidationIssue,
} from '../shared/cuttingSheetTypes.ts';
import type {
  ReminderDeliveryLog,
  ReminderRecipient,
  ReminderScheduleConfig,
  ReminderWorkspaceState,
} from '../shared/reminderTypes.ts';
import type { WebsiteControlConfig } from '../shared/controlPanelTypes.ts';
import {
  appendDeliveryLogToState,
  applyOutputQtyPatchToState,
  applyPackingQtyPatchToState,
  applySnapshotRestoreToState,
  applySyncedCuttingToState,
  buildInitialWorkspaceData,
  buildSafetyBackupPayload,
  createPasswordRecord,
  getProductionDataFromState,
  getPublicFoNeededFromState,
  getPublicMasterPlanFromState,
  getPublicWorkspaceFromState,
  getSyncVersionFromState,
  hasConfiguredSheetLinks,
  hydrateWorkspaceData,
  normalizeRecords,
  removeCuttingSheetLinkFromConfig,
  verifyPasswordAgainstAuth,
  type PersistedWorkspaceData,
  type RecordSheetPatch,
  type SmtpStoredConfig,
  type SyncVersionSnapshot,
} from '../server/workspaceLogic.ts';
import type { D1Database, WorkerEnv } from './cfTypes.ts';

const WORKSPACE_ROW_ID = 'primary';

export interface PendingPasswordOtpRecord {
  codeHash: string;
  salt: string;
  expiresAt: number;
  attempts: number;
  targetEmail: string;
}

const initializedDbs = new WeakSet<D1Database>();

export async function ensureD1Schema(db: D1Database): Promise<void> {
  if (initializedDbs.has(db)) return;
  try {
    await db.batch([
      db.prepare(
        `CREATE TABLE IF NOT EXISTS workspace_state (
          id TEXT PRIMARY KEY,
          data_json TEXT NOT NULL,
          updated_at TEXT NOT NULL
        )`
      ),
      db.prepare(
        `CREATE TABLE IF NOT EXISTS workspace_backups (
          id TEXT PRIMARY KEY,
          reason TEXT NOT NULL,
          payload_json TEXT NOT NULL,
          created_at TEXT NOT NULL
        )`
      ),
      db.prepare(
        `CREATE INDEX IF NOT EXISTS idx_workspace_backups_created
         ON workspace_backups (created_at DESC)`
      ),
      db.prepare(
        `CREATE TABLE IF NOT EXISTS admin_otp (
          id INTEGER PRIMARY KEY CHECK (id = 1),
          code_hash TEXT NOT NULL,
          salt TEXT NOT NULL,
          expires_at INTEGER NOT NULL,
          attempts INTEGER NOT NULL DEFAULT 0,
          target_email TEXT NOT NULL
        )`
      ),
      db.prepare(
        `CREATE TABLE IF NOT EXISTS revoked_sessions (
          sid TEXT PRIMARY KEY,
          expires_at INTEGER NOT NULL
        )`
      ),
      db.prepare(
        `CREATE INDEX IF NOT EXISTS idx_revoked_sessions_exp
         ON revoked_sessions (expires_at)`
      ),
      db.prepare(
        `CREATE TABLE IF NOT EXISTS login_attempts (
          ip TEXT PRIMARY KEY,
          failures INTEGER NOT NULL DEFAULT 0,
          window_start INTEGER NOT NULL,
          locked_until INTEGER NOT NULL DEFAULT 0
        )`
      ),
      db.prepare(
        `CREATE TABLE IF NOT EXISTS rate_limits (
          bucket_key TEXT PRIMARY KEY,
          count INTEGER NOT NULL DEFAULT 0,
          reset_at INTEGER NOT NULL
        )`
      ),
      db.prepare(
        `CREATE TABLE IF NOT EXISTS sync_jobs (
          id TEXT PRIMARY KEY,
          status TEXT NOT NULL,
          trigger_type TEXT NOT NULL,
          force INTEGER NOT NULL DEFAULT 0,
          phase TEXT NOT NULL DEFAULT 'fetch',
          total_sources INTEGER NOT NULL DEFAULT 0,
          processed_sources INTEGER NOT NULL DEFAULT 0,
          current_source_index INTEGER NOT NULL DEFAULT 0,
          current_chunk_index INTEGER NOT NULL DEFAULT 0,
          completed_steps INTEGER NOT NULL DEFAULT 0,
          estimated_total_steps INTEGER NOT NULL DEFAULT 1,
          lock_until INTEGER NOT NULL DEFAULT 0,
          step_lock_until INTEGER NOT NULL DEFAULT 0,
          error_message TEXT,
          context_json TEXT NOT NULL,
          state_json TEXT NOT NULL,
          started_at TEXT NOT NULL,
          updated_at TEXT NOT NULL,
          completed_at TEXT
        )`
      ),
      db.prepare(
        `CREATE INDEX IF NOT EXISTS idx_sync_jobs_status_updated
         ON sync_jobs (status, updated_at DESC)`
      ),
      db.prepare(
        `CREATE TABLE IF NOT EXISTS sync_job_staging (
          job_id TEXT NOT NULL,
          seq INTEGER NOT NULL,
          kind TEXT NOT NULL,
          source_index INTEGER NOT NULL DEFAULT 0,
          payload_json TEXT NOT NULL,
          created_at TEXT NOT NULL,
          PRIMARY KEY (job_id, seq)
        )`
      ),
      db.prepare(
        `CREATE INDEX IF NOT EXISTS idx_sync_job_staging_job_kind
         ON sync_job_staging (job_id, kind, seq)`
      ),
    ]);
    initializedDbs.add(db);
  } catch (err) {
    initializedDbs.delete(db);
    throw err;
  }
}

async function writeSafetyBackupD1(
  db: D1Database,
  state: PersistedWorkspaceData,
  reason: string
): Promise<void> {
  const safeReason = reason.replace(/[^a-z0-9_-]/gi, '-').toLowerCase().slice(0, 48) || 'backup';
  const createdAt = new Date().toISOString();
  const id = `${createdAt.replace(/[:.]/g, '-')}-${safeReason}-${Math.random().toString(36).slice(2, 7)}`;
  const payload = JSON.stringify(buildSafetyBackupPayload(state));
  await db
    .prepare(
      `INSERT INTO workspace_backups (id, reason, payload_json, created_at)
       VALUES (?, ?, ?, ?)`
    )
    .bind(id, safeReason, payload, createdAt)
    .run();

  await db
    .prepare(
      `DELETE FROM workspace_backups
       WHERE id NOT IN (
         SELECT id FROM workspace_backups
         ORDER BY created_at DESC
         LIMIT 15
       )`
    )
    .run();
}

export async function saveWorkspaceStateD1(
  env: WorkerEnv,
  state: PersistedWorkspaceData,
  safetyReason?: string
): Promise<void> {
  await ensureD1Schema(env.DB);
  if (safetyReason) {
    try {
      const existing = await env.DB.prepare(
        `SELECT data_json FROM workspace_state WHERE id = ?`
      )
        .bind(WORKSPACE_ROW_ID)
        .first<{ data_json: string }>();
      if (existing?.data_json) {
        const parsedPrev = JSON.parse(existing.data_json) as PersistedWorkspaceData;
        if (parsedPrev?.records?.length) {
          await writeSafetyBackupD1(env.DB, parsedPrev, safetyReason);
        }
      }
    } catch {
      // Do not fail primary save if safety snapshot insert fails
    }
  }

  const serialized = JSON.stringify(state);
  await env.DB.prepare(
    `INSERT INTO workspace_state (id, data_json, updated_at)
     VALUES (?, ?, ?)
     ON CONFLICT(id) DO UPDATE SET
       data_json = excluded.data_json,
       updated_at = excluded.updated_at`
  )
    .bind(WORKSPACE_ROW_ID, serialized, state.updatedAtIso)
    .run();
}

export async function getWorkspaceStateD1(env: WorkerEnv): Promise<PersistedWorkspaceData> {
  await ensureD1Schema(env.DB);
  const row = await env.DB.prepare(
    `SELECT data_json FROM workspace_state WHERE id = ?`
  )
    .bind(WORKSPACE_ROW_ID)
    .first<{ data_json: string }>();

  if (row?.data_json) {
    try {
      const parsed = JSON.parse(row.data_json) as Partial<PersistedWorkspaceData>;
      const hydrated = hydrateWorkspaceData(parsed, {
        initialAdminPassword: env.ADMIN_PASSWORD,
        recoveryEmail: env.ADMIN_RECOVERY_EMAIL,
      });
      if (hydrated) {
        if (hydrated.needsSave) {
          await saveWorkspaceStateD1(env, hydrated.state);
        }
        return hydrated.state;
      }
    } catch (err) {
      console.error('Failed to parse workspace_state row in D1:', err);
    }
  }

  const initial = buildInitialWorkspaceData({
    initialAdminPassword: env.ADMIN_PASSWORD,
    recoveryEmail: env.ADMIN_RECOVERY_EMAIL,
  });
  await saveWorkspaceStateD1(env, initial);
  return initial;
}

export async function getSyncVersionSnapshotD1(env: WorkerEnv): Promise<SyncVersionSnapshot> {
  const state = await getWorkspaceStateD1(env);
  return getSyncVersionFromState(state);
}

export async function getPublicWorkspaceStateD1(env: WorkerEnv, isAdmin = false) {
  const state = await getWorkspaceStateD1(env);
  return getPublicWorkspaceFromState(state, isAdmin);
}

export async function getPublicMasterPlanStateD1(env: WorkerEnv, factoryFilter?: FactoryName) {
  const state = await getWorkspaceStateD1(env);
  return getPublicMasterPlanFromState(state, factoryFilter);
}

export async function getPublicFoNeededStateD1(
  env: WorkerEnv,
  factoryFilter?: FactoryName | null
) {
  const state = await getWorkspaceStateD1(env);
  return getPublicFoNeededFromState(state, factoryFilter);
}

export async function getProductionDataStateD1(
  env: WorkerEnv,
  filters?: { factory?: FactoryName | null; dateIso?: string | null }
) {
  const state = await getWorkspaceStateD1(env);
  return getProductionDataFromState(state, filters);
}

export async function updatePlanningWorkspaceD1(
  env: WorkerEnv,
  data: {
    meta: MasterPlanMeta;
    records: PlanningRecord[];
    cuttingEntries: DailyCuttingEntry[];
    referenceDateIso: string;
    hasCustomEdits: boolean;
  }
): Promise<PersistedWorkspaceData> {
  const current = await getWorkspaceStateD1(env);
  const reason = current.records.length !== data.records.length ? 'before-save' : undefined;
  const planChanged =
    current.records.length !== data.records.length ||
    current.meta.title !== data.meta.title ||
    current.meta.asOfDateIso !== data.meta.asOfDateIso;
  const next: PersistedWorkspaceData = {
    ...current,
    meta: data.meta,
    records: normalizeRecords(data.records),
    cuttingEntries: Array.isArray(data.cuttingEntries) ? data.cuttingEntries : [],
    referenceDateIso: data.referenceDateIso || current.referenceDateIso,
    hasCustomEdits: data.hasCustomEdits,
    updatedAtIso: new Date().toISOString(),
    cuttingSheetSync:
      planChanged && hasConfiguredSheetLinks(current.cuttingSheetSync)
        ? { ...current.cuttingSheetSync, lastContentHash: '' }
        : current.cuttingSheetSync,
  };
  await saveWorkspaceStateD1(env, next, reason);
  return next;
}

export async function resetPlanningWorkspaceD1(env: WorkerEnv): Promise<PersistedWorkspaceData> {
  const current = await getWorkspaceStateD1(env);
  const defaults = buildInitialWorkspaceData({
    initialAdminPassword: env.ADMIN_PASSWORD,
    recoveryEmail: env.ADMIN_RECOVERY_EMAIL,
  });
  const next: PersistedWorkspaceData = {
    ...current,
    meta: defaults.meta,
    records: defaults.records,
    cuttingEntries: [],
    referenceDateIso: new Date().toISOString().slice(0, 10),
    hasCustomEdits: false,
    updatedAtIso: new Date().toISOString(),
    cuttingSheetSync: hasConfiguredSheetLinks(current.cuttingSheetSync)
      ? { ...current.cuttingSheetSync, lastContentHash: '' }
      : current.cuttingSheetSync,
  };
  await saveWorkspaceStateD1(env, next, 'before-reset');
  return next;
}

export async function updateRecordsOutputQtyD1(
  env: WorkerEnv,
  recordIds: string[],
  outputQty: number | null
): Promise<{ updatedCount: number; updatedAtIso: string; records: PlanningRecord[] }> {
  const current = await getWorkspaceStateD1(env);
  const result = applyOutputQtyPatchToState(current, recordIds, outputQty);
  if (result.updatedCount > 0) {
    await saveWorkspaceStateD1(env, result.nextState);
  }
  return {
    updatedCount: result.updatedCount,
    updatedAtIso: result.updatedAtIso,
    records: result.records,
  };
}

export async function updateRecordsPackingQtyD1(
  env: WorkerEnv,
  recordIds: string[],
  packingQty: number | null
): Promise<{ updatedCount: number; updatedAtIso: string; records: PlanningRecord[] }> {
  const current = await getWorkspaceStateD1(env);
  const result = applyPackingQtyPatchToState(current, recordIds, packingQty);
  if (result.updatedCount > 0) {
    await saveWorkspaceStateD1(env, result.nextState);
  }
  return {
    updatedCount: result.updatedCount,
    updatedAtIso: result.updatedAtIso,
    records: result.records,
  };
}

export async function getSiteConfigD1(env: WorkerEnv): Promise<WebsiteControlConfig> {
  return (await getWorkspaceStateD1(env)).siteConfig;
}

export async function updateSiteConfigD1(
  env: WorkerEnv,
  patch: Partial<WebsiteControlConfig>
): Promise<WebsiteControlConfig> {
  const current = await getWorkspaceStateD1(env);
  const nextSiteConfig: WebsiteControlConfig = {
    ...current.siteConfig,
    ...patch,
  };
  const next: PersistedWorkspaceData = {
    ...current,
    updatedAtIso: new Date().toISOString(),
    siteConfig: nextSiteConfig,
  };
  await saveWorkspaceStateD1(env, next);
  return nextSiteConfig;
}

export async function getAdminAuthUpdatedAtIsoD1(env: WorkerEnv): Promise<string | null> {
  const auth = (await getWorkspaceStateD1(env)).adminAuth;
  return auth?.updatedAtIso || null;
}

export async function isAdminPasswordConfiguredD1(env: WorkerEnv): Promise<boolean> {
  const auth = (await getWorkspaceStateD1(env)).adminAuth;
  return Boolean(auth?.passwordHash && auth?.passwordSalt);
}

export async function bootstrapInitialAdminPasswordD1(
  env: WorkerEnv,
  plainPassword: string,
  recoveryEmail?: string
): Promise<void> {
  const trimmed = plainPassword.trim();
  if (trimmed.length < 8) {
    throw new Error('Admin password must be at least 8 characters long.');
  }
  const current = await getWorkspaceStateD1(env);
  if (current.adminAuth?.passwordHash && current.adminAuth?.passwordSalt) {
    throw new Error('Admin password is already configured.');
  }
  const next: PersistedWorkspaceData = {
    ...current,
    updatedAtIso: new Date().toISOString(),
    siteConfig: recoveryEmail
      ? { ...current.siteConfig, recoveryEmail: recoveryEmail.trim().toLowerCase() }
      : current.siteConfig,
    adminAuth: createPasswordRecord(trimmed),
  };
  await saveWorkspaceStateD1(env, next);
}

export async function verifyAdminPasswordD1(
  env: WorkerEnv,
  candidate: string
): Promise<boolean> {
  const current = await getWorkspaceStateD1(env);
  return verifyPasswordAgainstAuth(candidate, current.adminAuth);
}

export async function updateAdminPasswordD1(
  env: WorkerEnv,
  newPlainPassword: string
): Promise<void> {
  const current = await getWorkspaceStateD1(env);
  const next: PersistedWorkspaceData = {
    ...current,
    updatedAtIso: new Date().toISOString(),
    adminAuth: createPasswordRecord(newPlainPassword),
  };
  await saveWorkspaceStateD1(env, next);
}

export async function restoreWorkspaceSnapshotD1(
  env: WorkerEnv,
  snapshot: {
    meta: MasterPlanMeta;
    records: PlanningRecord[];
    cuttingEntries?: DailyCuttingEntry[];
    referenceDateIso?: string;
    reminders?: Partial<ReminderWorkspaceState>;
    siteConfig?: Partial<WebsiteControlConfig>;
    cuttingSheetSync?: Partial<CuttingSheetSyncConfig>;
  }
): Promise<PersistedWorkspaceData> {
  const current = await getWorkspaceStateD1(env);
  const next = applySnapshotRestoreToState(current, snapshot);
  await saveWorkspaceStateD1(env, next, 'before-restore');
  return next;
}

export async function updateReminderScheduleD1(
  env: WorkerEnv,
  patch: Partial<ReminderScheduleConfig>
): Promise<ReminderWorkspaceState> {
  const current = await getWorkspaceStateD1(env);
  const nextReminders: ReminderWorkspaceState = {
    ...current.reminders,
    schedule: {
      ...current.reminders.schedule,
      ...patch,
    },
  };
  await saveWorkspaceStateD1(env, {
    ...current,
    updatedAtIso: new Date().toISOString(),
    reminders: nextReminders,
  });
  return nextReminders;
}

export async function addReminderRecipientD1(
  env: WorkerEnv,
  recipient: ReminderRecipient
): Promise<ReminderWorkspaceState> {
  const current = await getWorkspaceStateD1(env);
  const nextReminders: ReminderWorkspaceState = {
    ...current.reminders,
    recipients: [...current.reminders.recipients, recipient],
  };
  await saveWorkspaceStateD1(env, {
    ...current,
    updatedAtIso: new Date().toISOString(),
    reminders: nextReminders,
  });
  return nextReminders;
}

export async function updateReminderRecipientD1(
  env: WorkerEnv,
  id: string,
  patch: Partial<ReminderRecipient>
): Promise<ReminderWorkspaceState> {
  const current = await getWorkspaceStateD1(env);
  const nextReminders: ReminderWorkspaceState = {
    ...current.reminders,
    recipients: current.reminders.recipients.map((r) => (r.id === id ? { ...r, ...patch } : r)),
  };
  await saveWorkspaceStateD1(env, {
    ...current,
    updatedAtIso: new Date().toISOString(),
    reminders: nextReminders,
  });
  return nextReminders;
}

export async function deleteReminderRecipientD1(
  env: WorkerEnv,
  id: string
): Promise<ReminderWorkspaceState> {
  const current = await getWorkspaceStateD1(env);
  const nextReminders: ReminderWorkspaceState = {
    ...current.reminders,
    recipients: current.reminders.recipients.filter((r) => r.id !== id),
  };
  await saveWorkspaceStateD1(env, {
    ...current,
    updatedAtIso: new Date().toISOString(),
    reminders: nextReminders,
  });
  return nextReminders;
}

export async function appendReminderDeliveryLogD1(
  env: WorkerEnv,
  log: ReminderDeliveryLog
): Promise<ReminderWorkspaceState> {
  const current = await getWorkspaceStateD1(env);
  const next = appendDeliveryLogToState(current, log);
  await saveWorkspaceStateD1(env, next);
  return next.reminders;
}

export async function getStoredSmtpConfigD1(env: WorkerEnv): Promise<SmtpStoredConfig | null> {
  return (await getWorkspaceStateD1(env)).smtpConfig ?? null;
}

export async function saveStoredSmtpConfigD1(
  env: WorkerEnv,
  smtpConfig: SmtpStoredConfig | null
): Promise<void> {
  const current = await getWorkspaceStateD1(env);
  await saveWorkspaceStateD1(env, {
    ...current,
    updatedAtIso: new Date().toISOString(),
    smtpConfig,
  });
}

export async function updateCuttingSheetSyncConfigD1(
  env: WorkerEnv,
  patch: Partial<CuttingSheetSyncConfig>
): Promise<CuttingSheetSyncConfig> {
  const current = await getWorkspaceStateD1(env);
  const nextSync: CuttingSheetSyncConfig = {
    ...current.cuttingSheetSync,
    ...patch,
    factoryUrls:
      patch.factoryUrls !== undefined
        ? { ...patch.factoryUrls }
        : { ...(current.cuttingSheetSync.factoryUrls ?? {}) },
    outputFactoryUrls:
      patch.outputFactoryUrls !== undefined
        ? { ...patch.outputFactoryUrls }
        : { ...(current.cuttingSheetSync.outputFactoryUrls ?? {}) },
    packingFactoryUrls:
      patch.packingFactoryUrls !== undefined
        ? { ...patch.packingFactoryUrls }
        : { ...(current.cuttingSheetSync.packingFactoryUrls ?? {}) },
    factoryStatuses:
      patch.factoryStatuses !== undefined
        ? { ...patch.factoryStatuses }
        : { ...(current.cuttingSheetSync.factoryStatuses ?? {}) },
    logs: patch.logs !== undefined ? patch.logs : current.cuttingSheetSync.logs,
  };
  if (patch.enabled === undefined && hasConfiguredSheetLinks(nextSync)) {
    nextSync.enabled = true;
  }
  await saveWorkspaceStateD1(env, {
    ...current,
    updatedAtIso: new Date().toISOString(),
    cuttingSheetSync: nextSync,
  });
  return nextSync;
}

export async function removeCuttingSheetLinkD1(
  env: WorkerEnv,
  target: { role: CuttingSheetLinkRole; scope: CuttingSheetLinkScope }
): Promise<CuttingSheetSyncConfig> {
  const current = await getWorkspaceStateD1(env);
  const nextSync = removeCuttingSheetLinkFromConfig(current.cuttingSheetSync, target);
  await saveWorkspaceStateD1(env, {
    ...current,
    updatedAtIso: new Date().toISOString(),
    cuttingSheetSync: nextSync,
  });
  return nextSync;
}

export async function applySyncedCuttingDataD1(
  env: WorkerEnv,
  params: {
    syncedEntries?: DailyCuttingEntry[];
    replaceSheetEntries: boolean;
    scopedFactories?: FactoryName[];
    recordUpdates?: RecordSheetPatch[];
    productionRows?: NormalizedProductionRow[];
    replaceProductionRows?: boolean;
    validationIssues?: SheetValidationIssue[];
    unmappedHeaders?: string[];
    syncPatch: Partial<CuttingSheetSyncConfig>;
    logEntry?: CuttingSheetSyncLog;
  }
): Promise<PersistedWorkspaceData> {
  const current = await getWorkspaceStateD1(env);
  const next = applySyncedCuttingToState(current, params);
  await saveWorkspaceStateD1(env, next);
  return next;
}

// =========================================================================
// PERSISTENT ADMIN OTP STATE (SURVIVES WORKER ISOLATE RESTARTS)
// =========================================================================
export async function getPendingOtpD1(env: WorkerEnv): Promise<PendingPasswordOtpRecord | null> {
  await ensureD1Schema(env.DB);
  const row = await env.DB.prepare(
    `SELECT code_hash, salt, expires_at, attempts, target_email
     FROM admin_otp
     WHERE id = 1`
  ).first<{
    code_hash: string;
    salt: string;
    expires_at: number;
    attempts: number;
    target_email: string;
  }>();
  if (!row) return null;
  return {
    codeHash: row.code_hash,
    salt: row.salt,
    expiresAt: Number(row.expires_at),
    attempts: Number(row.attempts),
    targetEmail: row.target_email,
  };
}

export async function savePendingOtpD1(
  env: WorkerEnv,
  otp: PendingPasswordOtpRecord
): Promise<void> {
  await ensureD1Schema(env.DB);
  await env.DB.prepare(
    `INSERT INTO admin_otp (id, code_hash, salt, expires_at, attempts, target_email)
     VALUES (1, ?, ?, ?, ?, ?)
     ON CONFLICT(id) DO UPDATE SET
       code_hash = excluded.code_hash,
       salt = excluded.salt,
       expires_at = excluded.expires_at,
       attempts = excluded.attempts,
       target_email = excluded.target_email`
  )
    .bind(otp.codeHash, otp.salt, otp.expiresAt, otp.attempts, otp.targetEmail)
    .run();
}

export async function incrementPendingOtpAttemptD1(env: WorkerEnv): Promise<void> {
  await ensureD1Schema(env.DB);
  await env.DB.prepare(`UPDATE admin_otp SET attempts = attempts + 1 WHERE id = 1`).run();
}

export async function clearPendingOtpD1(env: WorkerEnv): Promise<void> {
  await ensureD1Schema(env.DB);
  await env.DB.prepare(`DELETE FROM admin_otp WHERE id = 1`).run();
}

// =========================================================================
// BOUNDED BATCH SYNC JOB & STAGING PERSISTENCE IN D1
// =========================================================================
export interface SyncJobDbRow {
  id: string;
  status: 'running' | 'committing' | 'completed' | 'failed' | 'cancelled';
  trigger_type: 'Auto' | 'Manual';
  force: number;
  phase: 'fetch' | 'parse' | 'commit';
  total_sources: number;
  processed_sources: number;
  current_source_index: number;
  current_chunk_index: number;
  completed_steps: number;
  estimated_total_steps: number;
  lock_until: number;
  step_lock_until: number;
  error_message: string | null;
  context_json: string;
  state_json: string;
  started_at: string;
  updated_at: string;
  completed_at: string | null;
}

export interface SyncJobStagingDbRow {
  job_id: string;
  seq: number;
  kind: string;
  source_index: number;
  payload_json: string;
  created_at: string;
}

export async function findActiveSyncJobD1(
  env: WorkerEnv,
  nowMs: number
): Promise<SyncJobDbRow | null> {
  await ensureD1Schema(env.DB);
  return env.DB.prepare(
    `SELECT * FROM sync_jobs
     WHERE status IN ('running', 'committing') AND lock_until > ?
     ORDER BY updated_at DESC
     LIMIT 1`
  )
    .bind(nowMs)
    .first<SyncJobDbRow>();
}

export async function getSyncJobRowD1(
  env: WorkerEnv,
  jobId: string
): Promise<SyncJobDbRow | null> {
  await ensureD1Schema(env.DB);
  return env.DB.prepare(`SELECT * FROM sync_jobs WHERE id = ?`)
    .bind(jobId)
    .first<SyncJobDbRow>();
}

export async function getLatestSyncJobRowD1(env: WorkerEnv): Promise<SyncJobDbRow | null> {
  await ensureD1Schema(env.DB);
  return env.DB.prepare(
    `SELECT * FROM sync_jobs ORDER BY started_at DESC LIMIT 1`
  ).first<SyncJobDbRow>();
}

export async function createSyncJobRowD1(env: WorkerEnv, row: SyncJobDbRow): Promise<void> {
  await ensureD1Schema(env.DB);
  await env.DB.prepare(
    `INSERT INTO sync_jobs (
      id, status, trigger_type, force, phase,
      total_sources, processed_sources, current_source_index, current_chunk_index,
      completed_steps, estimated_total_steps, lock_until, step_lock_until,
      error_message, context_json, state_json, started_at, updated_at, completed_at
    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
  )
    .bind(
      row.id,
      row.status,
      row.trigger_type,
      row.force,
      row.phase,
      row.total_sources,
      row.processed_sources,
      row.current_source_index,
      row.current_chunk_index,
      row.completed_steps,
      row.estimated_total_steps,
      row.lock_until,
      row.step_lock_until,
      row.error_message,
      row.context_json,
      row.state_json,
      row.started_at,
      row.updated_at,
      row.completed_at
    )
    .run();
}

export async function acquireSyncJobStepLeaseD1(
  env: WorkerEnv,
  jobId: string,
  nowMs: number,
  leaseMs: number
): Promise<boolean> {
  await ensureD1Schema(env.DB);
  const nextStepLock = nowMs + leaseMs;
  const nextJobLock = nowMs + Math.max(leaseMs, 60_000);
  const res = await env.DB.prepare(
    `UPDATE sync_jobs
     SET step_lock_until = ?, lock_until = ?, updated_at = ?
     WHERE id = ? AND status = 'running' AND step_lock_until <= ?`
  )
    .bind(nextStepLock, nextJobLock, new Date(nowMs).toISOString(), jobId, nowMs)
    .run();
  return Number(res.meta?.changes ?? 0) > 0;
}

export async function reopenFailedSyncJobD1(
  env: WorkerEnv,
  jobId: string,
  nowMs: number
): Promise<boolean> {
  await ensureD1Schema(env.DB);
  const res = await env.DB.prepare(
    `UPDATE sync_jobs
     SET status = 'running',
         error_message = NULL,
         lock_until = ?,
         step_lock_until = 0,
         updated_at = ?
     WHERE id = ? AND status = 'failed'`
  )
    .bind(nowMs + 60_000, new Date(nowMs).toISOString(), jobId)
    .run();
  return Number(res.meta?.changes ?? 0) > 0;
}

export async function updateSyncJobProgressD1(
  env: WorkerEnv,
  jobId: string,
  patch: {
    status?: SyncJobDbRow['status'];
    phase?: SyncJobDbRow['phase'];
    processed_sources?: number;
    current_source_index?: number;
    current_chunk_index?: number;
    completed_steps?: number;
    estimated_total_steps?: number;
    lock_until?: number;
    step_lock_until?: number;
    error_message?: string | null;
    state_json?: string;
    updated_at: string;
    completed_at?: string | null;
  }
): Promise<void> {
  await ensureD1Schema(env.DB);
  const sets: string[] = ['updated_at = ?'];
  const binds: unknown[] = [patch.updated_at];

  if (patch.status !== undefined) {
    sets.push('status = ?');
    binds.push(patch.status);
  }
  if (patch.phase !== undefined) {
    sets.push('phase = ?');
    binds.push(patch.phase);
  }
  if (patch.processed_sources !== undefined) {
    sets.push('processed_sources = ?');
    binds.push(patch.processed_sources);
  }
  if (patch.current_source_index !== undefined) {
    sets.push('current_source_index = ?');
    binds.push(patch.current_source_index);
  }
  if (patch.current_chunk_index !== undefined) {
    sets.push('current_chunk_index = ?');
    binds.push(patch.current_chunk_index);
  }
  if (patch.completed_steps !== undefined) {
    sets.push('completed_steps = ?');
    binds.push(patch.completed_steps);
  }
  if (patch.estimated_total_steps !== undefined) {
    sets.push('estimated_total_steps = ?');
    binds.push(patch.estimated_total_steps);
  }
  if (patch.lock_until !== undefined) {
    sets.push('lock_until = ?');
    binds.push(patch.lock_until);
  }
  if (patch.step_lock_until !== undefined) {
    sets.push('step_lock_until = ?');
    binds.push(patch.step_lock_until);
  }
  if (patch.error_message !== undefined) {
    sets.push('error_message = ?');
    binds.push(patch.error_message);
  }
  if (patch.state_json !== undefined) {
    sets.push('state_json = ?');
    binds.push(patch.state_json);
  }
  if (patch.completed_at !== undefined) {
    sets.push('completed_at = ?');
    binds.push(patch.completed_at);
  }

  binds.push(jobId);
  await env.DB.prepare(`UPDATE sync_jobs SET ${sets.join(', ')} WHERE id = ?`)
    .bind(...binds)
    .run();
}

export async function upsertSyncJobStagingRowsD1(
  env: WorkerEnv,
  rows: SyncJobStagingDbRow[]
): Promise<void> {
  if (rows.length === 0) return;
  await ensureD1Schema(env.DB);
  const BATCH_SIZE = 15;
  for (let i = 0; i < rows.length; i += BATCH_SIZE) {
    const slice = rows.slice(i, i + BATCH_SIZE);
    await env.DB.batch(
      slice.map((r) =>
        env.DB.prepare(
          `INSERT OR REPLACE INTO sync_job_staging (
            job_id, seq, kind, source_index, payload_json, created_at
          ) VALUES (?, ?, ?, ?, ?, ?)`
        ).bind(r.job_id, r.seq, r.kind, r.source_index, r.payload_json, r.created_at)
      )
    );
  }
}

export async function getSyncJobStagingRowBySeqD1(
  env: WorkerEnv,
  jobId: string,
  seq: number
): Promise<SyncJobStagingDbRow | null> {
  await ensureD1Schema(env.DB);
  return env.DB.prepare(
    `SELECT * FROM sync_job_staging WHERE job_id = ? AND seq = ?`
  )
    .bind(jobId, seq)
    .first<SyncJobStagingDbRow>();
}

export async function getSyncJobStagingRowsByKindAndSourceD1(
  env: WorkerEnv,
  jobId: string,
  kind: string,
  sourceIndex: number
): Promise<SyncJobStagingDbRow[]> {
  await ensureD1Schema(env.DB);
  const res = await env.DB.prepare(
    `SELECT * FROM sync_job_staging
     WHERE job_id = ? AND kind = ? AND source_index = ?
     ORDER BY seq ASC`
  )
    .bind(jobId, kind, sourceIndex)
    .all<SyncJobStagingDbRow>();
  return res.results ?? [];
}

export async function getSyncJobStagingRowsByKindD1(
  env: WorkerEnv,
  jobId: string,
  kind: string
): Promise<SyncJobStagingDbRow[]> {
  await ensureD1Schema(env.DB);
  const res = await env.DB.prepare(
    `SELECT * FROM sync_job_staging
     WHERE job_id = ? AND kind = ?
     ORDER BY seq ASC`
  )
    .bind(jobId, kind)
    .all<SyncJobStagingDbRow>();
  return res.results ?? [];
}

export async function deleteSyncJobStagingForSourceD1(
  env: WorkerEnv,
  jobId: string,
  kind: string,
  sourceIndex: number
): Promise<void> {
  await ensureD1Schema(env.DB);
  await env.DB.prepare(
    `DELETE FROM sync_job_staging WHERE job_id = ? AND kind = ? AND source_index = ?`
  )
    .bind(jobId, kind, sourceIndex)
    .run();
}

export async function cleanupSyncJobStagingD1(env: WorkerEnv, jobId: string): Promise<void> {
  await ensureD1Schema(env.DB);
  await env.DB.prepare(`DELETE FROM sync_job_staging WHERE job_id = ?`).bind(jobId).run();
}

export async function cleanupOldSyncJobsD1(env: WorkerEnv): Promise<void> {
  await ensureD1Schema(env.DB);
  // Keep latest 10 sync job headers for audit, remove staging for finished/cancelled jobs
  await env.DB.batch([
    env.DB.prepare(
      `DELETE FROM sync_job_staging
       WHERE job_id IN (
         SELECT id FROM sync_jobs WHERE status IN ('completed', 'cancelled')
       )`
    ),
    env.DB.prepare(
      `DELETE FROM sync_jobs
       WHERE status IN ('completed', 'cancelled')
         AND id NOT IN (
           SELECT id FROM sync_jobs ORDER BY started_at DESC LIMIT 10
         )`
    ),
  ]);
}

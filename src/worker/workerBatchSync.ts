import { Buffer } from 'node:buffer';
import {
  ALLOWED_FACTORIES,
  type DailyCuttingEntry,
  type FactoryName,
  type PlanningRecord,
} from '../shared/plannerTypes.ts';
import type {
  CuttingSheetSyncConfig,
  CuttingSheetSyncLog,
  CuttingSheetSyncMode,
  FactorySyncScheduleState,
  FactorySyncStatusMap,
  NormalizedProductionRow,
  ProductionSyncSummary,
  SheetValidationIssue,
  SyncJobPhase,
  SyncJobProgressSnapshot,
  SyncStepDiagnostic,
} from '../shared/cuttingSheetTypes.ts';
import type { RecordSheetPatch } from '../server/workspaceLogic.ts';
import {
  aggregateChunkDeltasToParsedResult,
  assertValidXlsxMagicBytes,
  buildRecordLookupIndex,
  collectConfiguredSheetSourcesForFactory,
  fastBufferHashHex,
  fetchSheetPayload,
  mergeProductionRowsList,
  parseOnlineCuttingSheetCsv,
  splitCsvRawRecordSlices,
  type ChunkedSheetDelta,
  type CuttingSheetSourceDescriptor,
  type ParsedSheetResult,
  type SyncRecordCompact,
} from '../server/cuttingSheetCore.ts';
import type { WorkerEnv } from './cfTypes.ts';
import {
  acquireSyncJobStepLeaseD1,
  applySyncedCuttingDataD1,
  cleanupOldSyncJobsD1,
  cleanupSyncJobStagingD1,
  createSyncJobRowD1,
  deleteSyncJobStagingForSourceD1,
  findActiveSyncJobD1,
  getFactorySyncSchedulesD1,
  getLatestSyncJobRowD1,
  getSyncJobRowD1,
  getSyncJobStagingRowBySeqD1,
  getSyncJobStagingRowsByKindAndSourceD1,
  getSyncJobStagingRowsByKindD1,
  getSyncSchedulerMetaD1,
  getWorkspaceStateD1,
  reopenFailedSyncJobD1,
  updateSyncJobProgressD1,
  updateSyncSchedulerMetaD1,
  upsertFactorySyncScheduleD1,
  upsertSyncJobStagingRowsD1,
  type SyncJobDbRow,
  type SyncJobStagingDbRow,
} from './d1Store.ts';
import {
  MAX_UPLOAD_BYTES,
  assertSafeExternalUrlWorker,
  toSafeClientErrorWorker,
} from './workerSecurity.ts';

export const CSV_BATCH_ROW_LIMIT = 60;
export const XLSX_B64_PART_CHARS = 400_000;
export const STEP_LEASE_MS = 45_000;
export const STAGGER_GAP_MS = 10 * 60_000;
export const CYCLE_REPEAT_MS = 24 * 60 * 60_000;
const MAX_STEP_DIAGNOSTICS = 25;

interface SyncJobContext {
  targetFactory: FactoryName;
  syncMode: CuttingSheetSyncMode;
  referenceDateIso: string;
  prevSourceHashes: Record<string, string>;
  prevLastContentHash: string;
  records: SyncRecordCompact[];
}

interface SourceRuntimeState {
  status: 'pending' | 'unchanged' | 'client_xlsx' | 'parsing' | 'done';
  format: 'csv' | 'xlsx' | null;
  totalChunks: number;
  xlsxPartsCount?: number;
  sourceHash: string;
  matchedRows: number;
  unmatchedCount: number;
  stagedRowsCount: number;
}

interface SyncJobRuntimeState {
  sources: CuttingSheetSourceDescriptor[];
  sourceStates: SourceRuntimeState[];
  sourceErrors: string[];
  forceReparseRemaining: boolean;
  requeueSources: number[];
  stepDiagnostics: SyncStepDiagnostic[];
}

interface StagedDeltaRecord {
  sourceIndex: number;
  delta: ChunkedSheetDelta;
}

function getStagingSeqRawCsv(sourceIndex: number, chunkIndex: number): number {
  return sourceIndex * 100_000 + chunkIndex;
}

function getStagingSeqXlsxPart(sourceIndex: number, partIndex: number): number {
  return sourceIndex * 100_000 + 50_000 + partIndex;
}

function getStagingSeqParsedDelta(sourceIndex: number, chunkIndex: number): number {
  return sourceIndex * 100_000 + 80_000 + chunkIndex;
}

function roundMs(val: number): number {
  return Math.max(0, Math.round(val * 100) / 100);
}

function appendStepDiagnostic(
  runtime: SyncJobRuntimeState,
  diag: SyncStepDiagnostic
): void {
  if (!Array.isArray(runtime.stepDiagnostics)) {
    runtime.stepDiagnostics = [];
  }
  runtime.stepDiagnostics.push(diag);
  if (runtime.stepDiagnostics.length > MAX_STEP_DIAGNOSTICS) {
    runtime.stepDiagnostics = runtime.stepDiagnostics.slice(-MAX_STEP_DIAGNOSTICS);
  }
}

function toProgressSnapshot(row: SyncJobDbRow): SyncJobProgressSnapshot {
  let runtime: SyncJobRuntimeState | null = null;
  try {
    runtime = JSON.parse(row.state_json) as SyncJobRuntimeState;
  } catch {
    runtime = null;
  }

  const targetFactory: FactoryName = ALLOWED_FACTORIES.includes(row.target_factory)
    ? row.target_factory
    : 'ALEX 1';
  const currentSource = runtime?.sources?.[row.current_source_index] ?? null;
  const currentSourceState = runtime?.sourceStates?.[row.current_source_index] ?? null;
  const totalStagedRows = (runtime?.sourceStates ?? []).reduce(
    (sum, s) => sum + (s.stagedRowsCount || 0),
    0
  );
  const totalMatchedRows = (runtime?.sourceStates ?? []).reduce(
    (sum, s) => sum + (s.matchedRows || 0),
    0
  );
  const diagnostics = Array.isArray(runtime?.stepDiagnostics) ? runtime.stepDiagnostics : [];
  const lastDiag = diagnostics.length > 0 ? diagnostics[diagnostics.length - 1] : undefined;

  return {
    jobId: row.id,
    targetFactory,
    status: row.status,
    trigger: row.trigger_type,
    force: Boolean(row.force),
    phase: row.phase,
    totalSources: row.total_sources,
    processedSources: row.processed_sources,
    currentSourceIndex: row.current_source_index,
    currentSourceLabel:
      row.phase === 'commit'
        ? `Finalizing & Committing ${targetFactory} to D1`
        : row.phase === 'client_xlsx'
          ? `${currentSource?.label || targetFactory} (Browser XLSX Extraction)`
          : currentSource
            ? currentSource.label
            : 'Complete',
    completedSteps: row.completed_steps,
    estimatedTotalSteps: Math.max(row.estimated_total_steps, row.completed_steps, 1),
    stagedRowsCount: totalStagedRows,
    matchedRowsCount: totalMatchedRows,
    errorMessage: row.error_message,
    canResume: row.status === 'failed',
    startedAtIso: row.started_at,
    updatedAtIso: row.updated_at,
    completedAtIso: row.completed_at,
    sourceErrors: runtime?.sourceErrors ?? [],
    requiresClientXlsxExtract: row.phase === 'client_xlsx',
    clientXlsxSourceIndex: row.phase === 'client_xlsx' ? row.current_source_index : undefined,
    clientXlsxPartsCount:
      row.phase === 'client_xlsx' ? (currentSourceState?.xlsxPartsCount ?? 0) : undefined,
    clientXlsxSourceLabel:
      row.phase === 'client_xlsx' ? (currentSource?.label ?? targetFactory) : undefined,
    lastStepWallMs: lastDiag?.wallMs,
    lastStepD1Ms: lastDiag?.d1Ms,
    lastStepRowsProcessed: lastDiag?.rowsProcessed,
    cpuTimeAvailable: false,
    stepDiagnostics: diagnostics,
  };
}

function advanceCursorToNextSource(
  runtime: SyncJobRuntimeState,
  currentSourceIdx: number
): {
  nextSourceIndex: number;
  nextChunkIndex: number;
  nextPhase: SyncJobPhase;
} {
  if (runtime.requeueSources.length > 0) {
    const nextIdx = runtime.requeueSources.shift()!;
    return {
      nextSourceIndex: nextIdx,
      nextChunkIndex: 0,
      nextPhase: 'fetch',
    };
  }
  const nextSequential = currentSourceIdx + 1;
  for (let i = nextSequential; i < runtime.sources.length; i++) {
    const st = runtime.sourceStates[i];
    if (!st || st.status === 'pending' || st.status === 'parsing' || st.status === 'client_xlsx') {
      return {
        nextSourceIndex: i,
        nextChunkIndex: 0,
        nextPhase:
          st?.status === 'parsing'
            ? 'parse'
            : st?.status === 'client_xlsx'
              ? 'client_xlsx'
              : 'fetch',
      };
    }
  }
  return {
    nextSourceIndex: runtime.sources.length,
    nextChunkIndex: 0,
    nextPhase: 'commit',
  };
}

export async function startSyncJobWorker(
  env: WorkerEnv,
  options?: {
    targetFactory?: FactoryName;
    trigger?: 'Auto' | 'Manual';
    force?: boolean;
    resumeJobId?: string;
  }
): Promise<{
  ok: boolean;
  statusCode?: number;
  resumed?: boolean;
  activeConflict?: boolean;
  job?: SyncJobProgressSnapshot;
  factorySchedules?: FactorySyncScheduleState[];
  error?: string;
}> {
  const nowMs = Date.now();
  const nowIso = new Date(nowMs).toISOString();

  // Enforce global single-factory lock across D1
  const active = await findActiveSyncJobD1(env, nowMs);
  if (active) {
    if (options?.resumeJobId && active.id === options.resumeJobId && active.step_lock_until <= nowMs) {
      return {
        ok: true,
        resumed: true,
        job: toProgressSnapshot(active),
        factorySchedules: await getFactorySyncSchedulesD1(env),
      };
    }
    const activeFactory = ALLOWED_FACTORIES.includes(active.target_factory)
      ? active.target_factory
      : 'Another factory';
    return {
      ok: false,
      statusCode: 409,
      activeConflict: true,
      job: toProgressSnapshot(active),
      factorySchedules: await getFactorySyncSchedulesD1(env),
      error: `Waiting for ${activeFactory} sync to finish. Only one factory may synchronize at a time.`,
    };
  }

  if (options?.resumeJobId) {
    const existing = await getSyncJobRowD1(env, options.resumeJobId);
    if (!existing) {
      return { ok: false, statusCode: 404, error: 'Sync job to resume was not found.' };
    }
    if (existing.status !== 'failed') {
      return {
        ok: true,
        resumed: false,
        job: toProgressSnapshot(existing),
        factorySchedules: await getFactorySyncSchedulesD1(env),
      };
    }
    const reopened = await reopenFailedSyncJobD1(env, existing.id, nowMs);
    if (!reopened) {
      return {
        ok: false,
        statusCode: 409,
        error: 'Could not reopen failed sync job because its state changed.',
      };
    }
    await upsertFactorySyncScheduleD1(env, existing.target_factory, {
      status: 'Syncing',
      lastAttemptAtIso: nowIso,
      queued: false,
      lastError: null,
      activeJobId: existing.id,
    });
    const updatedRow = await getSyncJobRowD1(env, existing.id);
    return {
      ok: true,
      resumed: true,
      job: updatedRow ? toProgressSnapshot(updatedRow) : toProgressSnapshot(existing),
      factorySchedules: await getFactorySyncSchedulesD1(env),
    };
  }

  const targetFactory = options?.targetFactory;
  if (!targetFactory || !ALLOWED_FACTORIES.includes(targetFactory)) {
    return {
      ok: false,
      statusCode: 400,
      error: 'Please choose a single factory (ALEX 1, ALEX 3, ALEX 5, or ALEX 12) to synchronize.',
    };
  }

  await cleanupOldSyncJobsD1(env);

  const state = await getWorkspaceStateD1(env);
  const cfg = state.cuttingSheetSync;
  const sources = collectConfiguredSheetSourcesForFactory(cfg, targetFactory);

  if (sources.length === 0) {
    return {
      ok: false,
      statusCode: 400,
      error: `No online cutting, output, or packing sheet URL configured for ${targetFactory}.`,
    };
  }

  // Scope compact records to targetFactory so job context JSON and lookup indexes stay minimal
  const compactRecords: SyncRecordCompact[] = state.records
    .filter((r) => r.factory === targetFactory)
    .map((r) => ({
      id: r.id,
      factory: r.factory,
      line: r.line,
      pgNumber: r.pgNumber,
      style: r.style,
      isManualRunning: r.isManualRunning,
      orderStatus: r.orderStatus,
    }));

  const context: SyncJobContext = {
    targetFactory,
    syncMode: cfg.syncMode,
    referenceDateIso: state.referenceDateIso || nowIso.slice(0, 10),
    prevSourceHashes: { ...(cfg.sourceHashes ?? {}) },
    prevLastContentHash: cfg.lastContentHash || '',
    records: compactRecords,
  };

  const runtime: SyncJobRuntimeState = {
    sources,
    sourceStates: sources.map(() => ({
      status: 'pending',
      format: null,
      totalChunks: 0,
      sourceHash: '',
      matchedRows: 0,
      unmatchedCount: 0,
      stagedRowsCount: 0,
    })),
    sourceErrors: [],
    forceReparseRemaining: Boolean(options?.force ?? true),
    requeueSources: [],
    stepDiagnostics: [],
  };

  const jobId = `SJ-${targetFactory.replace(/\s+/g, '')}-${nowMs.toString(36).toUpperCase()}-${Math.random()
    .toString(36)
    .slice(2, 5)
    .toUpperCase()}`;

  const row: SyncJobDbRow = {
    id: jobId,
    target_factory: targetFactory,
    status: 'running',
    trigger_type: options?.trigger === 'Auto' ? 'Auto' : 'Manual',
    force: options?.force === false ? 0 : 1,
    phase: 'fetch',
    total_sources: sources.length,
    processed_sources: 0,
    current_source_index: 0,
    current_chunk_index: 0,
    completed_steps: 0,
    estimated_total_steps: sources.length * 2 + 1,
    lock_until: nowMs + 60_000,
    step_lock_until: 0,
    error_message: null,
    context_json: JSON.stringify(context),
    state_json: JSON.stringify(runtime),
    started_at: nowIso,
    updated_at: nowIso,
    completed_at: null,
  };

  await createSyncJobRowD1(env, row);
  await upsertFactorySyncScheduleD1(env, targetFactory, {
    status: 'Syncing',
    lastAttemptAtIso: nowIso,
    queued: false,
    lastError: null,
    activeJobId: jobId,
  });

  return {
    ok: true,
    resumed: false,
    job: toProgressSnapshot(row),
    factorySchedules: await getFactorySyncSchedulesD1(env),
  };
}

export async function getSyncJobStatusWorker(
  env: WorkerEnv,
  jobId?: string | null
): Promise<{
  job: SyncJobProgressSnapshot | null;
  factorySchedules: FactorySyncScheduleState[];
}> {
  const [row, factorySchedules] = await Promise.all([
    jobId ? getSyncJobRowD1(env, jobId) : getLatestSyncJobRowD1(env),
    getFactorySyncSchedulesD1(env),
  ]);
  return {
    job: row ? toProgressSnapshot(row) : null,
    factorySchedules,
  };
}

export async function cancelSyncJobWorker(
  env: WorkerEnv,
  jobId: string
): Promise<{
  ok: boolean;
  job?: SyncJobProgressSnapshot;
  factorySchedules?: FactorySyncScheduleState[];
  error?: string;
}> {
  const row = await getSyncJobRowD1(env, jobId);
  if (!row) {
    return { ok: false, error: 'Sync job not found.' };
  }
  const nowIso = new Date().toISOString();
  await updateSyncJobProgressD1(env, jobId, {
    status: 'cancelled',
    lock_until: 0,
    step_lock_until: 0,
    updated_at: nowIso,
    completed_at: nowIso,
    error_message: `${row.target_factory} sync cancelled by admin. Existing data preserved.`,
  });
  await cleanupSyncJobStagingD1(env, jobId);
  await upsertFactorySyncScheduleD1(env, row.target_factory, {
    status: 'Waiting',
    queued: false,
    activeJobId: null,
    lastError: 'Cancelled by admin. Existing data preserved.',
  });
  const [updated, factorySchedules] = await Promise.all([
    getSyncJobRowD1(env, jobId),
    getFactorySyncSchedulesD1(env),
  ]);
  return {
    ok: true,
    job: updated ? toProgressSnapshot(updated) : undefined,
    factorySchedules,
  };
}

export async function getStagedXlsxPartWorker(
  env: WorkerEnv,
  params: { jobId: string; sourceIndex: number; partIndex: number }
): Promise<{
  ok: boolean;
  statusCode?: number;
  partIndex?: number;
  totalParts?: number;
  payload?: string;
  error?: string;
}> {
  const job = await getSyncJobRowD1(env, params.jobId);
  if (!job) {
    return { ok: false, statusCode: 404, error: 'Sync job not found.' };
  }
  let runtime: SyncJobRuntimeState | null = null;
  try {
    runtime = JSON.parse(job.state_json) as SyncJobRuntimeState;
  } catch {
    runtime = null;
  }
  const srcState = runtime?.sourceStates?.[params.sourceIndex];
  const row = await getSyncJobStagingRowBySeqD1(
    env,
    params.jobId,
    getStagingSeqXlsxPart(params.sourceIndex, params.partIndex)
  );
  if (!row) {
    return {
      ok: false,
      statusCode: 404,
      error: 'Staged XLSX payload chunk not found.',
    };
  }
  return {
    ok: true,
    partIndex: params.partIndex,
    totalParts: srcState?.xlsxPartsCount ?? 1,
    payload: row.payload_json,
  };
}

export async function stageClientCsvChunksWorker(
  env: WorkerEnv,
  params: { jobId: string; sourceIndex: number; chunks: string[] }
): Promise<{
  ok: boolean;
  statusCode?: number;
  job?: SyncJobProgressSnapshot;
  factorySchedules?: FactorySyncScheduleState[];
  error?: string;
}> {
  const wallStart = performance.now();
  let d1Ms = 0;
  const timedD1 = async <T>(fn: () => Promise<T>): Promise<T> => {
    const t0 = performance.now();
    try {
      return await fn();
    } finally {
      d1Ms += performance.now() - t0;
    }
  };

  const job = await timedD1(() => getSyncJobRowD1(env, params.jobId));
  if (!job) {
    return { ok: false, statusCode: 404, error: 'Sync job not found.' };
  }
  if (job.status !== 'running' || job.phase !== 'client_xlsx') {
    return {
      ok: false,
      statusCode: 409,
      error: 'Sync job is not waiting for client XLSX CSV staging.',
      job: toProgressSnapshot(job),
    };
  }
  if (job.current_source_index !== params.sourceIndex) {
    return {
      ok: false,
      statusCode: 409,
      error: 'Source index mismatch for staged CSV upload.',
      job: toProgressSnapshot(job),
    };
  }

  let runtime: SyncJobRuntimeState;
  try {
    runtime = JSON.parse(job.state_json) as SyncJobRuntimeState;
  } catch {
    return { ok: false, statusCode: 500, error: 'Corrupt sync job state.' };
  }

  // Enforce strict <= 60 data rows per staged chunk
  const boundedChunks: string[] = [];
  for (const rawChunk of params.chunks) {
    if (typeof rawChunk !== 'string' || !rawChunk.trim()) continue;
    const sliced = splitCsvRawRecordSlices(rawChunk, CSV_BATCH_ROW_LIMIT);
    if (sliced.chunks.length > 0) {
      for (const ch of sliced.chunks) boundedChunks.push(ch);
    } else {
      boundedChunks.push(rawChunk);
    }
  }

  const nowIso = new Date().toISOString();
  const srcIdx = params.sourceIndex;
  const srcState = runtime.sourceStates[srcIdx];
  const srcLabel = runtime.sources[srcIdx]?.label || job.target_factory;

  const stagingRows: SyncJobStagingDbRow[] = boundedChunks.map((chunkText, cIdx) => ({
    job_id: job.id,
    seq: getStagingSeqRawCsv(srcIdx, cIdx),
    kind: 'raw_csv_chunk',
    source_index: srcIdx,
    payload_json: chunkText,
    created_at: nowIso,
  }));

  await timedD1(async () => {
    await deleteSyncJobStagingForSourceD1(env, job.id, 'xlsx_b64_part', srcIdx);
    if (stagingRows.length > 0) {
      await upsertSyncJobStagingRowsD1(env, stagingRows);
    }
  });

  srcState.format = 'csv';
  srcState.totalChunks = boundedChunks.length;
  srcState.xlsxPartsCount = 0;
  srcState.status = boundedChunks.length > 0 ? 'parsing' : 'done';

  appendStepDiagnostic(runtime, {
    jobId: job.id,
    targetFactory: job.target_factory,
    phase: 'client_xlsx',
    sourceLabel: srcLabel,
    batchNumber: job.completed_steps + 1,
    rowsProcessed: 0,
    result: 'ok',
    wallMs: roundMs(performance.now() - wallStart),
    d1Ms: roundMs(d1Ms),
    cpuTimeAvailable: false,
    recordedAtIso: nowIso,
  });

  const extraSteps = Math.max(0, boundedChunks.length - 1);
  if (boundedChunks.length === 0) {
    const cursor = advanceCursorToNextSource(runtime, srcIdx);
    await timedD1(() =>
      updateSyncJobProgressD1(env, job.id, {
        phase: cursor.nextPhase,
        processed_sources: job.processed_sources + 1,
        current_source_index: cursor.nextSourceIndex,
        current_chunk_index: cursor.nextChunkIndex,
        completed_steps: job.completed_steps + 1,
        estimated_total_steps: job.estimated_total_steps + extraSteps,
        step_lock_until: 0,
        lock_until: Date.now() + 60_000,
        updated_at: nowIso,
        state_json: JSON.stringify(runtime),
      })
    );
  } else {
    await timedD1(() =>
      updateSyncJobProgressD1(env, job.id, {
        phase: 'parse',
        current_chunk_index: 0,
        completed_steps: job.completed_steps + 1,
        estimated_total_steps: job.estimated_total_steps + extraSteps,
        step_lock_until: 0,
        lock_until: Date.now() + 60_000,
        updated_at: nowIso,
        state_json: JSON.stringify(runtime),
      })
    );
  }

  const [updatedRow, factorySchedules] = await timedD1(() =>
    Promise.all([getSyncJobRowD1(env, job.id), getFactorySyncSchedulesD1(env)])
  );
  return {
    ok: true,
    job: updatedRow ? toProgressSnapshot(updatedRow) : undefined,
    factorySchedules,
  };
}

export async function stepSyncJobWorker(
  env: WorkerEnv,
  params: { jobId: string; resume?: boolean }
): Promise<{
  ok: boolean;
  statusCode?: number;
  done: boolean;
  busy?: boolean;
  canResume?: boolean;
  error?: string;
  job?: SyncJobProgressSnapshot;
  factorySchedules?: FactorySyncScheduleState[];
  result?: {
    updated: boolean;
    message: string;
    records: PlanningRecord[];
    cuttingEntries: DailyCuttingEntry[];
    productionRows: NormalizedProductionRow[];
    syncSummary?: ProductionSyncSummary;
    cuttingSheetSync: CuttingSheetSyncConfig;
  };
}> {
  const wallStart = performance.now();
  let d1Ms = 0;
  const timedD1 = async <T>(fn: () => Promise<T>): Promise<T> => {
    const t0 = performance.now();
    try {
      return await fn();
    } finally {
      d1Ms += performance.now() - t0;
    }
  };

  const nowMs = Date.now();
  let job = await timedD1(() => getSyncJobRowD1(env, params.jobId));
  if (!job) {
    return {
      ok: false,
      statusCode: 404,
      done: true,
      error: 'Sync job not found.',
    };
  }

  if (job.status === 'completed') {
    return {
      ok: true,
      done: true,
      job: toProgressSnapshot(job),
      factorySchedules: await timedD1(() => getFactorySyncSchedulesD1(env)),
    };
  }
  if (job.status === 'cancelled') {
    return {
      ok: false,
      statusCode: 409,
      done: true,
      error: 'Sync job was cancelled.',
      job: toProgressSnapshot(job),
      factorySchedules: await timedD1(() => getFactorySyncSchedulesD1(env)),
    };
  }
  if (job.status === 'failed') {
    if (params.resume) {
      await timedD1(() => reopenFailedSyncJobD1(env, job!.id, nowMs));
      const reopened = await timedD1(() => getSyncJobRowD1(env, job!.id));
      if (!reopened) {
        return { ok: false, statusCode: 404, done: true, error: 'Sync job disappeared.' };
      }
      job = reopened;
      await timedD1(() =>
        upsertFactorySyncScheduleD1(env, job!.target_factory, {
          status: 'Syncing',
          lastAttemptAtIso: new Date(nowMs).toISOString(),
          lastError: null,
          activeJobId: job!.id,
        })
      );
    } else {
      return {
        ok: false,
        statusCode: 409,
        done: false,
        canResume: true,
        error: job.error_message || 'Previous batch failed. Click Resume to continue.',
        job: toProgressSnapshot(job),
        factorySchedules: await timedD1(() => getFactorySyncSchedulesD1(env)),
      };
    }
  }

  if (job.phase === 'client_xlsx') {
    return {
      ok: true,
      done: false,
      job: toProgressSnapshot(job),
      factorySchedules: await timedD1(() => getFactorySyncSchedulesD1(env)),
    };
  }

  const leased = await timedD1(() =>
    acquireSyncJobStepLeaseD1(env, job!.id, nowMs, STEP_LEASE_MS)
  );
  if (!leased) {
    const latest = await timedD1(() => getSyncJobRowD1(env, job!.id));
    return {
      ok: true,
      done: false,
      busy: true,
      job: latest ? toProgressSnapshot(latest) : toProgressSnapshot(job),
    };
  }

  let runtime: SyncJobRuntimeState;
  let ctx: SyncJobContext;
  try {
    ctx = JSON.parse(job.context_json) as SyncJobContext;
    runtime = JSON.parse(job.state_json) as SyncJobRuntimeState;
  } catch {
    const errIso = new Date().toISOString();
    await timedD1(() =>
      updateSyncJobProgressD1(env, job!.id, {
        status: 'failed',
        error_message: 'Corrupt sync job metadata. Existing production data untouched.',
        lock_until: 0,
        step_lock_until: 0,
        updated_at: errIso,
      })
    );
    await timedD1(() =>
      upsertFactorySyncScheduleD1(env, job!.target_factory, {
        status: 'Failed',
        lastError: 'Corrupt sync job metadata. Existing data preserved.',
        nextScheduledAtIso: new Date(Date.now() + CYCLE_REPEAT_MS).toISOString(),
        queued: false,
        activeJobId: null,
      })
    );
    const [failedRow, factorySchedules] = await timedD1(() =>
      Promise.all([getSyncJobRowD1(env, job!.id), getFactorySyncSchedulesD1(env)])
    );
    return {
      ok: false,
      statusCode: 500,
      done: false,
      canResume: false,
      error: 'Corrupt sync job metadata.',
      job: failedRow ? toProgressSnapshot(failedRow) : undefined,
      factorySchedules,
    };
  }

  const targetFactory: FactoryName = ctx.targetFactory || job.target_factory || 'ALEX 1';

  try {
    // =========================================================================
    // PHASE C: VALIDATE & COMMIT SINGLE FACTORY ATOMICALLY TO D1
    // =========================================================================
    if (job.phase === 'commit' || job.current_source_index >= runtime.sources.length) {
      const commitIso = new Date().toISOString();
      const nextScheduleIso = new Date(Date.now() + CYCLE_REPEAT_MS).toISOString();
      await timedD1(() =>
        updateSyncJobProgressD1(env, job!.id, {
          status: 'committing',
          phase: 'commit',
          updated_at: commitIso,
        })
      );

      const stagedDeltaRows = await timedD1(() =>
        getSyncJobStagingRowsByKindD1(env, job!.id, 'parsed_delta')
      );
      const deltasBySource = new Map<number, ChunkedSheetDelta[]>();
      for (const srow of stagedDeltaRows) {
        const parsedRec = JSON.parse(srow.payload_json) as StagedDeltaRecord;
        const list = deltasBySource.get(parsedRec.sourceIndex) ?? [];
        list.push(parsedRec.delta);
        deltasBySource.set(parsedRec.sourceIndex, list);
      }

      const allUnchanged =
        !job.force &&
        runtime.sourceStates.length > 0 &&
        runtime.sourceStates.every((s) => s.status === 'unchanged');

      if (allUnchanged) {
        const currentWs = await timedD1(() => getWorkspaceStateD1(env));
        const msg = `Checked ${targetFactory} at ${commitIso.slice(11, 16)} UTC — Sheet unchanged (existing data preserved).`;
        const nextState = await timedD1(() =>
          applySyncedCuttingDataD1(env, {
            targetFactory,
            replaceSheetEntries: false,
            syncPatch: {
              lastCheckedAtIso: commitIso,
              lastStatus: 'Success',
              lastMessage: msg,
              factoryStatuses: {
                [targetFactory]: {
                  ...(currentWs.cuttingSheetSync.factoryStatuses?.[targetFactory] ?? {
                    entriesCount: 0,
                    totalQty: 0,
                  }),
                  status: 'Success',
                  lastSyncedAtIso: commitIso,
                  message: `Up to date (unchanged at ${commitIso.slice(11, 16)} UTC)`,
                },
              },
            },
          })
        );
        appendStepDiagnostic(runtime, {
          jobId: job.id,
          targetFactory,
          phase: 'commit',
          sourceLabel: targetFactory,
          batchNumber: job.completed_steps + 1,
          rowsProcessed: 0,
          result: 'unchanged',
          wallMs: roundMs(performance.now() - wallStart),
          d1Ms: roundMs(d1Ms),
          cpuTimeAvailable: false,
          recordedAtIso: commitIso,
        });
        await timedD1(async () => {
          await updateSyncJobProgressD1(env, job!.id, {
            status: 'completed',
            phase: 'commit',
            completed_steps: job!.completed_steps + 1,
            estimated_total_steps: job!.completed_steps + 1,
            lock_until: 0,
            step_lock_until: 0,
            updated_at: commitIso,
            completed_at: commitIso,
            state_json: JSON.stringify(runtime),
          });
          await upsertFactorySyncScheduleD1(env, targetFactory, {
            status: 'Success',
            lastSuccessAtIso: commitIso,
            nextScheduledAtIso: nextScheduleIso,
            queued: false,
            lastError: null,
            activeJobId: null,
          });
          await cleanupSyncJobStagingD1(env, job!.id);
        });
        const [doneRow, factorySchedules] = await timedD1(() =>
          Promise.all([getSyncJobRowD1(env, job!.id), getFactorySyncSchedulesD1(env)])
        );
        return {
          ok: true,
          done: true,
          job: doneRow ? toProgressSnapshot(doneRow) : undefined,
          factorySchedules,
          result: {
            updated: false,
            message: msg,
            records: nextState.records,
            cuttingEntries: nextState.cuttingEntries,
            productionRows: nextState.productionRows ?? [],
            syncSummary: nextState.cuttingSheetSync.productionSyncSummary,
            cuttingSheetSync: nextState.cuttingSheetSync,
          },
        };
      }

      // Assemble targetFactory parsed results strictly
      const mergedByRecordId = new Map<string, DailyCuttingEntry>();
      const mergedUpdatesMap = new Map<
        string,
        {
          primaryRecordId: string;
          recordIds: Set<string>;
          plannedQty: number | null;
          dailyTargetQty: number | null;
          cuttingInputQty: number | null;
          outputQty: number | null;
          packingQty: number | null;
          remarks: Set<string>;
          foFullQtyReleased: boolean;
        }
      >();
      const collectedAllProdRows: NormalizedProductionRow[] = [];
      const collectedValidationIssues: SheetValidationIssue[] = [];
      const collectedUnmappedHeaders: string[] = [];
      const factoryStatusesPatch: FactorySyncStatusMap = {};
      const nextSourceHashes: Record<string, string> = { ...ctx.prevSourceHashes };
      let totalMatchedRows = 0;
      let totalUnmatched = 0;
      const allSamples: string[] = [];

      const recordById = new Map<string, SyncRecordCompact>();
      for (const r of ctx.records) {
        if (r.factory === targetFactory) {
          recordById.set(r.id, r);
        }
      }

      for (let idx = 0; idx < runtime.sources.length; idx++) {
        const src = runtime.sources[idx];
        const srcState = runtime.sourceStates[idx];
        if (srcState?.sourceHash) {
          nextSourceHashes[src.sourceKey] = srcState.sourceHash;
        }
        const sourceDeltas = deltasBySource.get(idx) ?? [];
        if (sourceDeltas.length === 0) continue;

        const parsed: ParsedSheetResult = aggregateChunkDeltasToParsedResult(sourceDeltas, {
          referenceDateIso: ctx.referenceDateIso,
        });

        totalMatchedRows += parsed.matchedRows;
        totalUnmatched += parsed.unmatchedCount;
        for (const s of parsed.sampleUnmatched) {
          if (allSamples.length < 6 && !allSamples.includes(s)) allSamples.push(s);
        }
        for (const prow of parsed.productionRows) {
          if (!prow.key || !/^\d{4}-\d{2}-\d{2}$/.test(prow.dateIso)) continue;
          if (prow.factory !== '' && prow.factory !== targetFactory) continue;
          if (
            (prow.cuttingQty !== null && (!Number.isFinite(prow.cuttingQty) || prow.cuttingQty < 0)) ||
            (prow.outputQty !== null && (!Number.isFinite(prow.outputQty) || prow.outputQty < 0)) ||
            (prow.packingQty !== null && (!Number.isFinite(prow.packingQty) || prow.packingQty < 0))
          ) {
            continue;
          }
          collectedAllProdRows.push(
            prow.factory === '' ? { ...prow, factory: targetFactory } : prow
          );
        }
        for (const uh of parsed.unmappedHeaders) {
          if (!collectedUnmappedHeaders.includes(uh)) collectedUnmappedHeaders.push(uh);
        }
        for (const vi of parsed.validationIssues) {
          if (collectedValidationIssues.length < 100) collectedValidationIssues.push(vi);
        }

        for (const upd of parsed.recordUpdates) {
          const scopedIds = upd.recordIds.filter((id) => recordById.has(id));
          if (scopedIds.length === 0) continue;
          const key =
            upd.primaryRecordId && recordById.has(upd.primaryRecordId)
              ? upd.primaryRecordId
              : scopedIds[0];

          const prev = mergedUpdatesMap.get(key);
          if (prev) {
            for (const rid of scopedIds) prev.recordIds.add(rid);
            if (upd.plannedQty !== undefined && upd.plannedQty !== null) prev.plannedQty = upd.plannedQty;
            if (upd.dailyTargetQty !== undefined && upd.dailyTargetQty !== null) {
              prev.dailyTargetQty = upd.dailyTargetQty;
            }
            if (upd.cuttingInputQty !== undefined && upd.cuttingInputQty !== null) {
              prev.cuttingInputQty = upd.cuttingInputQty;
            }
            if (upd.outputQty !== undefined && upd.outputQty !== null) prev.outputQty = upd.outputQty;
            if (upd.packingQty !== undefined && upd.packingQty !== null) prev.packingQty = upd.packingQty;
            if (upd.sheetRemark) prev.remarks.add(upd.sheetRemark);
            if (upd.foFullQtyReleased) prev.foFullQtyReleased = true;
          } else {
            mergedUpdatesMap.set(key, {
              primaryRecordId: key,
              recordIds: new Set(scopedIds),
              plannedQty: upd.plannedQty ?? null,
              dailyTargetQty: upd.dailyTargetQty ?? null,
              cuttingInputQty: upd.cuttingInputQty ?? null,
              outputQty: upd.outputQty ?? null,
              packingQty: upd.packingQty ?? null,
              remarks: upd.sheetRemark ? new Set([upd.sheetRemark]) : new Set(),
              foFullQtyReleased: Boolean(upd.foFullQtyReleased),
            });
          }
        }

        for (const entry of parsed.entries) {
          if (entry.factory !== targetFactory) continue;
          const existing = mergedByRecordId.get(entry.recordId);
          if (!existing || entry.dateIso > existing.dateIso) {
            mergedByRecordId.set(entry.recordId, { ...entry });
          } else if (entry.dateIso === existing.dateIso) {
            existing.cuttingQty = Math.max(existing.cuttingQty, entry.cuttingQty);
          }
        }
      }

      const syncedEntries = Array.from(mergedByRecordId.values()).sort((a, b) =>
        b.dateIso.localeCompare(a.dateIso)
      );
      const recordUpdates: RecordSheetPatch[] = Array.from(mergedUpdatesMap.values()).map((u) => {
        const joinedRemark = Array.from(u.remarks).join(' · ').trim();
        return {
          primaryRecordId: u.primaryRecordId,
          recordIds: Array.from(u.recordIds),
          plannedQty: u.plannedQty,
          dailyTargetQty: u.dailyTargetQty,
          cuttingInputQty: u.cuttingInputQty,
          outputQty: u.outputQty,
          packingQty: u.packingQty,
          sheetRemark: joinedRemark || undefined,
          foFullQtyReleased: u.foFullQtyReleased,
        };
      });

      const mergedProdRows = mergeProductionRowsList(collectedAllProdRows, false);
      const batchQty = syncedEntries.reduce((sum, e) => sum + e.cuttingQty, 0);
      const canReplaceEntries = syncedEntries.length > 0;
      const hasAnyUpdate = canReplaceEntries || recordUpdates.length > 0;

      const outputUpdates = recordUpdates.filter((u) => u.outputQty !== undefined && u.outputQty !== null);
      const outputBatchQty = outputUpdates.reduce((sum, u) => sum + (u.outputQty || 0), 0);
      const packingUpdates = recordUpdates.filter((u) => u.packingQty !== undefined && u.packingQty !== null);
      const packingBatchQty = packingUpdates.reduce((sum, u) => sum + (u.packingQty || 0), 0);

      factoryStatusesPatch[targetFactory] = {
        status: hasAnyUpdate || mergedProdRows.length > 0 ? 'Success' : 'Error',
        lastSyncedAtIso: commitIso,
        entriesCount: syncedEntries.length,
        totalQty: batchQty,
        message:
          syncedEntries.length > 0
            ? `Latest PG cut: ${syncedEntries.length} PGs (${batchQty.toLocaleString()} pcs)${outputUpdates.length > 0 ? ` · Output: ${outputUpdates.length} PGs` : ''}${packingUpdates.length > 0 ? ` · Packing: ${packingUpdates.length} PGs` : ''}`
            : outputUpdates.length > 0
              ? `Output Qty: ${outputUpdates.length} PG(s) (${outputBatchQty.toLocaleString()} pcs)`
              : packingUpdates.length > 0
                ? `Packing Qty: ${packingUpdates.length} PG(s) (${packingBatchQty.toLocaleString()} pcs)`
                : mergedProdRows.length > 0
                  ? `Synced ${mergedProdRows.length} production rows`
                  : 'No PG# cutting, output, packing, or order qty found yet',
      };

      let summaryMsg = '';
      if (hasAnyUpdate) {
        const parts: string[] = [];
        if (syncedEntries.length > 0) {
          parts.push(`${syncedEntries.length} PG latest cutting totals (${batchQty.toLocaleString()} pcs)`);
        }
        if (outputUpdates.length > 0) {
          parts.push(`Output Qty for ${outputUpdates.length} PG(s) (${outputBatchQty.toLocaleString()} pcs)`);
        }
        if (packingUpdates.length > 0) {
          parts.push(`Packing Qty for ${packingUpdates.length} PG(s) (${packingBatchQty.toLocaleString()} pcs)`);
        }
        summaryMsg = `Synced ${targetFactory}: ${parts.join(' · ')} in ${job.completed_steps + 1} batches (other factories preserved).${
          totalUnmatched > 0 ? ` ${totalUnmatched} PG#/tab(s) not in Master Plan.` : ''
        }`;
      } else if (mergedProdRows.length > 0) {
        summaryMsg = `Synced ${mergedProdRows.length} production rows for ${targetFactory} cleanly in ${job.completed_steps + 1} batches.`;
      } else if (totalUnmatched > 0) {
        summaryMsg = `Connected to ${targetFactory} sheet, but 0 of ${totalUnmatched} PG# rows matched Master Plan (${allSamples.slice(0, 3).join(', ')}).`;
      } else {
        summaryMsg = `Connected to ${targetFactory} sheet, but no PG# cutting, output, packing, or order qty rows were found yet.`;
      }

      const logEntry: CuttingSheetSyncLog = {
        id: `CSYNC-${Date.now().toString(36).toUpperCase()}`,
        syncedAtIso: commitIso,
        trigger: job.trigger_type,
        status: hasAnyUpdate || mergedProdRows.length > 0 ? 'Updated' : 'Up to Date',
        matchedRows: totalMatchedRows,
        unmatchedCount: totalUnmatched,
        totalQty: batchQty,
        message: summaryMsg,
        sampleUnmatched: allSamples.length > 0 ? allSamples : undefined,
      };

      const compositeHash = Object.entries(nextSourceHashes)
        .sort(([a], [b]) => a.localeCompare(b))
        .map(([k, v]) => `${k}=${v}`)
        .join('|');

      const nextState = await timedD1(() =>
        applySyncedCuttingDataD1(env, {
          targetFactory,
          syncedEntries: canReplaceEntries ? syncedEntries : undefined,
          replaceSheetEntries: canReplaceEntries,
          scopedFactories: [targetFactory],
          recordUpdates,
          productionRows: mergedProdRows,
          replaceProductionRows: false,
          validationIssues: collectedValidationIssues,
          unmappedHeaders: collectedUnmappedHeaders,
          syncPatch: {
            lastCheckedAtIso: commitIso,
            lastUpdatedAtIso: hasAnyUpdate || mergedProdRows.length > 0 ? commitIso : undefined,
            lastStatus: runtime.sourceErrors.length > 0 ? 'Error' : 'Success',
            lastMessage: summaryMsg,
            lastContentHash: compositeHash,
            sourceHashes: nextSourceHashes,
            lastUnmatchedCount: totalUnmatched,
            factoryStatuses: factoryStatusesPatch,
          },
          logEntry,
        })
      );

      const rowsCommitted = Math.max(mergedProdRows.length, totalMatchedRows, syncedEntries.length);
      appendStepDiagnostic(runtime, {
        jobId: job.id,
        targetFactory,
        phase: 'commit',
        sourceLabel: `${targetFactory} Commit`,
        batchNumber: job.completed_steps + 1,
        rowsProcessed: rowsCommitted,
        result: 'ok',
        wallMs: roundMs(performance.now() - wallStart),
        d1Ms: roundMs(d1Ms),
        cpuTimeAvailable: false,
        recordedAtIso: commitIso,
      });

      await timedD1(async () => {
        await updateSyncJobProgressD1(env, job!.id, {
          status: 'completed',
          phase: 'commit',
          completed_steps: job!.completed_steps + 1,
          estimated_total_steps: job!.completed_steps + 1,
          lock_until: 0,
          step_lock_until: 0,
          updated_at: commitIso,
          completed_at: commitIso,
          state_json: JSON.stringify(runtime),
        });
        await upsertFactorySyncScheduleD1(env, targetFactory, {
          status: 'Success',
          lastSuccessAtIso: commitIso,
          nextScheduledAtIso: nextScheduleIso,
          queued: false,
          rowsProcessed: rowsCommitted,
          lastError: null,
          activeJobId: null,
        });
        await cleanupSyncJobStagingD1(env, job!.id);
      });

      const [doneRow, factorySchedules] = await timedD1(() =>
        Promise.all([getSyncJobRowD1(env, job!.id), getFactorySyncSchedulesD1(env)])
      );
      const nextSummary = nextState.cuttingSheetSync.productionSyncSummary;
      const prodDiffChanged =
        ((nextSummary?.addedCount ?? 0) +
          (nextSummary?.editedCount ?? 0) +
          (nextSummary?.deletedCount ?? 0)) >
        0;

      return {
        ok: true,
        done: true,
        job: doneRow ? toProgressSnapshot(doneRow) : undefined,
        factorySchedules,
        result: {
          updated: hasAnyUpdate || prodDiffChanged,
          message: summaryMsg,
          records: nextState.records,
          cuttingEntries: nextState.cuttingEntries,
          productionRows: nextState.productionRows ?? [],
          syncSummary: nextSummary,
          cuttingSheetSync: nextState.cuttingSheetSync,
        },
      };
    }

    // =========================================================================
    // PHASE A: FETCH ONE SHEET SOURCE & STAGE BOUNDED RAW SLICES
    // =========================================================================
    if (job.phase === 'fetch') {
      const srcIdx = job.current_source_index;
      const src = runtime.sources[srcIdx];
      const srcState = runtime.sourceStates[srcIdx];
      const stepIso = new Date().toISOString();

      const fetched = await fetchSheetPayload(
        src.url,
        assertSafeExternalUrlWorker,
        MAX_UPLOAD_BYTES,
        true
      );
      const sourceHash = fastBufferHashHex(`${ctx.syncMode}:${src.sourceKey}:`, [
        { tag: src.url, buffer: fetched.buffer },
      ]);

      // Skip parsing only if !force AND hash matches AND no other source changed
      if (
        !runtime.forceReparseRemaining &&
        ctx.prevSourceHashes[src.sourceKey] &&
        ctx.prevSourceHashes[src.sourceKey] === sourceHash
      ) {
        srcState.status = 'unchanged';
        srcState.sourceHash = sourceHash;
        appendStepDiagnostic(runtime, {
          jobId: job.id,
          targetFactory,
          phase: 'fetch',
          sourceLabel: src.label,
          batchNumber: job.completed_steps + 1,
          rowsProcessed: 0,
          result: 'unchanged',
          wallMs: roundMs(performance.now() - wallStart),
          d1Ms: roundMs(d1Ms),
          cpuTimeAvailable: false,
          recordedAtIso: stepIso,
        });
        const cursor = advanceCursorToNextSource(runtime, srcIdx);
        await timedD1(() =>
          updateSyncJobProgressD1(env, job!.id, {
            phase: cursor.nextPhase,
            processed_sources: job!.processed_sources + 1,
            current_source_index: cursor.nextSourceIndex,
            current_chunk_index: cursor.nextChunkIndex,
            completed_steps: job!.completed_steps + 1,
            step_lock_until: 0,
            lock_until: Date.now() + 60_000,
            updated_at: stepIso,
            state_json: JSON.stringify(runtime),
          })
        );
        const [updatedRow, factorySchedules] = await timedD1(() =>
          Promise.all([getSyncJobRowD1(env, job!.id), getFactorySyncSchedulesD1(env)])
        );
        return {
          ok: true,
          done: false,
          job: updatedRow ? toProgressSnapshot(updatedRow) : undefined,
          factorySchedules,
        };
      }

      if (!runtime.forceReparseRemaining) {
        runtime.forceReparseRemaining = true;
        for (let prevIdx = 0; prevIdx < runtime.sourceStates.length; prevIdx++) {
          if (prevIdx !== srcIdx && runtime.sourceStates[prevIdx]?.status === 'unchanged') {
            runtime.sourceStates[prevIdx].status = 'pending';
            runtime.requeueSources.push(prevIdx);
          }
        }
      }

      if (fetched.kind === 'csv') {
        const sliced = splitCsvRawRecordSlices(fetched.text, CSV_BATCH_ROW_LIMIT);
        const stagingRows: SyncJobStagingDbRow[] = sliced.chunks.map((chunkText, cIdx) => ({
          job_id: job!.id,
          seq: getStagingSeqRawCsv(srcIdx, cIdx),
          kind: 'raw_csv_chunk',
          source_index: srcIdx,
          payload_json: chunkText,
          created_at: stepIso,
        }));
        await timedD1(() => upsertSyncJobStagingRowsD1(env, stagingRows));

        srcState.format = 'csv';
        srcState.sourceHash = sourceHash;
        srcState.totalChunks = sliced.chunks.length;
        srcState.status = sliced.chunks.length > 0 ? 'parsing' : 'done';

        appendStepDiagnostic(runtime, {
          jobId: job.id,
          targetFactory,
          phase: 'fetch',
          sourceLabel: src.label,
          batchNumber: job.completed_steps + 1,
          rowsProcessed: sliced.totalDataRows,
          result: 'ok',
          wallMs: roundMs(performance.now() - wallStart),
          d1Ms: roundMs(d1Ms),
          cpuTimeAvailable: false,
          recordedAtIso: stepIso,
        });

        const extraSteps = Math.max(0, sliced.chunks.length - 1);
        if (sliced.chunks.length === 0) {
          const cursor = advanceCursorToNextSource(runtime, srcIdx);
          await timedD1(() =>
            updateSyncJobProgressD1(env, job!.id, {
              phase: cursor.nextPhase,
              processed_sources: job!.processed_sources + 1,
              current_source_index: cursor.nextSourceIndex,
              current_chunk_index: cursor.nextChunkIndex,
              completed_steps: job!.completed_steps + 1,
              estimated_total_steps: job!.estimated_total_steps + extraSteps,
              step_lock_until: 0,
              lock_until: Date.now() + 60_000,
              updated_at: stepIso,
              state_json: JSON.stringify(runtime),
            })
          );
        } else {
          await timedD1(() =>
            updateSyncJobProgressD1(env, job!.id, {
              phase: 'parse',
              current_chunk_index: 0,
              completed_steps: job!.completed_steps + 1,
              estimated_total_steps: job!.estimated_total_steps + extraSteps,
              step_lock_until: 0,
              lock_until: Date.now() + 60_000,
              updated_at: stepIso,
              state_json: JSON.stringify(runtime),
            })
          );
        }

        const [updatedRow, factorySchedules] = await timedD1(() =>
          Promise.all([getSyncJobRowD1(env, job!.id), getFactorySyncSchedulesD1(env)])
        );
        return {
          ok: true,
          done: false,
          job: updatedRow ? toProgressSnapshot(updatedRow) : undefined,
          factorySchedules,
        };
      }

      // XLSX source: NEVER run SheetJS/ExcelJS inside Worker (Workers Free Plan 10ms CPU limit)
      assertValidXlsxMagicBytes(fetched.buffer);

      if (job.trigger_type === 'Auto') {
        const autoXlsxMsg = `${src.label}: XLSX-only source requires Admin "${targetFactory} — Sync Now" in browser to keep Worker CPU within Cloudflare Free Plan limits; existing ${targetFactory} data preserved.`;
        if (!runtime.sourceErrors.includes(autoXlsxMsg)) {
          runtime.sourceErrors.push(autoXlsxMsg);
        }
        appendStepDiagnostic(runtime, {
          jobId: job.id,
          targetFactory,
          phase: 'fetch',
          sourceLabel: src.label,
          batchNumber: job.completed_steps + 1,
          rowsProcessed: 0,
          result: 'failed',
          error: autoXlsxMsg,
          wallMs: roundMs(performance.now() - wallStart),
          d1Ms: roundMs(d1Ms),
          cpuTimeAvailable: false,
          recordedAtIso: stepIso,
        });
        await timedD1(async () => {
          await updateSyncJobProgressD1(env, job!.id, {
            status: 'failed',
            error_message: autoXlsxMsg,
            lock_until: 0,
            step_lock_until: 0,
            updated_at: stepIso,
            state_json: JSON.stringify(runtime),
          });
          await upsertFactorySyncScheduleD1(env, targetFactory, {
            status: 'Failed',
            lastError: autoXlsxMsg,
            nextScheduledAtIso: new Date(Date.now() + CYCLE_REPEAT_MS).toISOString(),
            queued: false,
            activeJobId: null,
          });
          await cleanupSyncJobStagingD1(env, job!.id);
        });
        const [failedRow, factorySchedules] = await timedD1(() =>
          Promise.all([getSyncJobRowD1(env, job!.id), getFactorySyncSchedulesD1(env)])
        );
        return {
          ok: false,
          statusCode: 422,
          done: true,
          canResume: false,
          error: autoXlsxMsg,
          job: failedRow ? toProgressSnapshot(failedRow) : undefined,
          factorySchedules,
        };
      }

      // Manual Admin Sync: stage raw XLSX base64 parts and hand extraction to Admin browser (0ms Worker CPU)
      const b64 = fetched.buffer.toString('base64');
      const stagingParts: SyncJobStagingDbRow[] = [];
      for (let off = 0, partIdx = 0; off < b64.length; off += XLSX_B64_PART_CHARS, partIdx++) {
        stagingParts.push({
          job_id: job.id,
          seq: getStagingSeqXlsxPart(srcIdx, partIdx),
          kind: 'xlsx_b64_part',
          source_index: srcIdx,
          payload_json: b64.slice(off, off + XLSX_B64_PART_CHARS),
          created_at: stepIso,
        });
      }
      await timedD1(() => upsertSyncJobStagingRowsD1(env, stagingParts));

      srcState.format = 'xlsx';
      srcState.sourceHash = sourceHash;
      srcState.xlsxPartsCount = stagingParts.length;
      srcState.totalChunks = 0;
      srcState.status = 'client_xlsx';

      appendStepDiagnostic(runtime, {
        jobId: job.id,
        targetFactory,
        phase: 'fetch',
        sourceLabel: src.label,
        batchNumber: job.completed_steps + 1,
        rowsProcessed: 0,
        result: 'ok',
        wallMs: roundMs(performance.now() - wallStart),
        d1Ms: roundMs(d1Ms),
        cpuTimeAvailable: false,
        recordedAtIso: stepIso,
      });

      await timedD1(() =>
        updateSyncJobProgressD1(env, job!.id, {
          phase: 'client_xlsx',
          current_chunk_index: 0,
          completed_steps: job!.completed_steps + 1,
          step_lock_until: 0,
          lock_until: Date.now() + 120_000,
          updated_at: stepIso,
          state_json: JSON.stringify(runtime),
        })
      );

      const [updatedRow, factorySchedules] = await timedD1(() =>
        Promise.all([getSyncJobRowD1(env, job!.id), getFactorySyncSchedulesD1(env)])
      );
      return {
        ok: true,
        done: false,
        job: updatedRow ? toProgressSnapshot(updatedRow) : undefined,
        factorySchedules,
      };
    }

    // =========================================================================
    // PHASE B: PARSE ONE BOUNDED CSV CHUNK (<= 60 DATA ROWS)
    // =========================================================================
    const srcIdx = job.current_source_index;
    const chunkIdx = job.current_chunk_index;
    const src = runtime.sources[srcIdx];
    const srcState = runtime.sourceStates[srcIdx];
    const stepIso = new Date().toISOString();
    const recordIndex = buildRecordLookupIndex(ctx.records);

    const rawChunkRow = await timedD1(() =>
      getSyncJobStagingRowBySeqD1(env, job!.id, getStagingSeqRawCsv(srcIdx, chunkIdx))
    );
    if (!rawChunkRow) {
      throw new Error(`Staged CSV batch ${chunkIdx + 1} missing for ${src.label}.`);
    }

    const parsedChunk: ParsedSheetResult = parseOnlineCuttingSheetCsv({
      csvText: rawChunkRow.payload_json,
      records: ctx.records,
      referenceDateIso: ctx.referenceDateIso,
      syncMode: ctx.syncMode,
      defaultFactory: src.defaultFactory,
      filterFactory: src.filterFactory ?? targetFactory,
      sheetLabel: src.label,
      sheetRole: src.sheetRole,
      recordIndex,
    });

    const deltaRecord: StagedDeltaRecord = {
      sourceIndex: srcIdx,
      delta: {
        dateBuckets: parsedChunk.dateBuckets ?? [],
        productionRows: parsedChunk.productionRows,
        validationIssues: parsedChunk.validationIssues,
        unmappedHeaders: parsedChunk.unmappedHeaders,
        matchedRows: parsedChunk.matchedRows,
        unmatchedCount: parsedChunk.unmatchedCount,
        sampleUnmatched: parsedChunk.sampleUnmatched,
        detectedLayout: parsedChunk.detectedLayout,
        sheetRole: src.sheetRole,
      },
    };

    await timedD1(() =>
      upsertSyncJobStagingRowsD1(env, [
        {
          job_id: job!.id,
          seq: getStagingSeqParsedDelta(srcIdx, chunkIdx),
          kind: 'parsed_delta',
          source_index: srcIdx,
          payload_json: JSON.stringify(deltaRecord),
          created_at: stepIso,
        },
      ])
    );

    srcState.matchedRows += parsedChunk.matchedRows;
    srcState.unmatchedCount += parsedChunk.unmatchedCount;
    srcState.stagedRowsCount += parsedChunk.productionRows.length;

    const batchRowsProcessed = Math.max(
      parsedChunk.productionRows.length,
      parsedChunk.matchedRows
    );
    appendStepDiagnostic(runtime, {
      jobId: job.id,
      targetFactory,
      phase: 'parse',
      sourceLabel: src.label,
      batchNumber: job.completed_steps + 1,
      rowsProcessed: batchRowsProcessed,
      result: 'ok',
      wallMs: roundMs(performance.now() - wallStart),
      d1Ms: roundMs(d1Ms),
      cpuTimeAvailable: false,
      recordedAtIso: stepIso,
    });

    const nextChunkIdx = chunkIdx + 1;
    if (nextChunkIdx >= srcState.totalChunks) {
      srcState.status = 'done';
      await timedD1(() =>
        deleteSyncJobStagingForSourceD1(env, job!.id, 'raw_csv_chunk', srcIdx)
      );
      const cursor = advanceCursorToNextSource(runtime, srcIdx);
      await timedD1(() =>
        updateSyncJobProgressD1(env, job!.id, {
          phase: cursor.nextPhase,
          processed_sources: job!.processed_sources + 1,
          current_source_index: cursor.nextSourceIndex,
          current_chunk_index: cursor.nextChunkIndex,
          completed_steps: job!.completed_steps + 1,
          step_lock_until: 0,
          lock_until: Date.now() + 60_000,
          updated_at: stepIso,
          state_json: JSON.stringify(runtime),
        })
      );
    } else {
      await timedD1(() =>
        updateSyncJobProgressD1(env, job!.id, {
          phase: 'parse',
          current_chunk_index: nextChunkIdx,
          completed_steps: job!.completed_steps + 1,
          step_lock_until: 0,
          lock_until: Date.now() + 60_000,
          updated_at: stepIso,
          state_json: JSON.stringify(runtime),
        })
      );
    }

    const [updatedRow, factorySchedules] = await timedD1(() =>
      Promise.all([getSyncJobRowD1(env, job!.id), getFactorySyncSchedulesD1(env)])
    );
    return {
      ok: true,
      done: false,
      job: updatedRow ? toProgressSnapshot(updatedRow) : undefined,
      factorySchedules,
    };
  } catch (err) {
    // Pause failed batch, preserve workspace_state, release global lock, and schedule +24h (no continuous retry loop)
    const safeMsg = toSafeClientErrorWorker(err, 'Batch step failed while syncing online sheet.');
    const srcLabel = runtime.sources?.[job.current_source_index]?.label || targetFactory;
    const fullErr = `${srcLabel} (Batch ${job.completed_steps + 1}): ${safeMsg}`;
    if (!runtime.sourceErrors.includes(fullErr)) {
      runtime.sourceErrors.push(fullErr);
    }
    const errIso = new Date().toISOString();
    appendStepDiagnostic(runtime, {
      jobId: job.id,
      targetFactory,
      phase: job.phase,
      sourceLabel: srcLabel,
      batchNumber: job.completed_steps + 1,
      rowsProcessed: 0,
      result: 'failed',
      error: safeMsg,
      wallMs: roundMs(performance.now() - wallStart),
      d1Ms: roundMs(d1Ms),
      cpuTimeAvailable: false,
      recordedAtIso: errIso,
    });
    await timedD1(async () => {
      await updateSyncJobProgressD1(env, job!.id, {
        status: 'failed',
        error_message: fullErr,
        lock_until: 0,
        step_lock_until: 0,
        updated_at: errIso,
        state_json: JSON.stringify(runtime),
      });
      await upsertFactorySyncScheduleD1(env, targetFactory, {
        status: 'Failed',
        lastError: fullErr,
        nextScheduledAtIso: new Date(Date.now() + CYCLE_REPEAT_MS).toISOString(),
        queued: false,
        activeJobId: job!.id,
      });
    });
    const [failedRow, factorySchedules] = await timedD1(() =>
      Promise.all([getSyncJobRowD1(env, job!.id), getFactorySyncSchedulesD1(env)])
    );
    return {
      ok: false,
      statusCode: 500,
      done: false,
      canResume: true,
      error: fullErr,
      job: failedRow ? toProgressSnapshot(failedRow) : undefined,
      factorySchedules,
    };
  }
}

/**
 * Staggered 10-minute Cloudflare Cron tick.
 * - Exits near-0ms if disabled or no links configured (without parsing workspace_state).
 * - Processes at most 1 factory and 1 bounded CSV batch per invocation.
 * - Enforces global lock and 10-minute inter-factory dispatch gap persisted in D1.
 */
export async function runStaggeredCronTickWorker(env: WorkerEnv): Promise<{
  action: 'idle' | 'stepped' | 'started' | 'queued_wait' | 'skipped';
  factory?: FactoryName;
  jobId?: string;
}> {
  const nowMs = Date.now();
  const nowIso = new Date(nowMs).toISOString();

  const meta = await getSyncSchedulerMetaD1(env);
  if (!meta.enabled || !meta.has_links) {
    return { action: 'idle' };
  }

  const [active, schedules] = await Promise.all([
    findActiveSyncJobD1(env, nowMs),
    getFactorySyncSchedulesD1(env),
  ]);

  // Queue any other due factories while a factory sync is active
  if (active) {
    for (const s of schedules) {
      if (s.factory === active.target_factory) continue;
      const isDue = !s.nextScheduledAtIso || Date.parse(s.nextScheduledAtIso) <= nowMs;
      if (isDue && s.status !== 'Failed' && s.status !== 'Syncing' && !s.queued) {
        await upsertFactorySyncScheduleD1(env, s.factory, { queued: true });
      }
    }
    if (
      active.trigger_type === 'Auto' &&
      active.phase !== 'client_xlsx' &&
      active.step_lock_until <= nowMs
    ) {
      await stepSyncJobWorker(env, { jobId: active.id });
      return { action: 'stepped', factory: active.target_factory, jobId: active.id };
    }
    return { action: 'queued_wait', factory: active.target_factory, jobId: active.id };
  }

  // Find due factories (exclude already Failed factories until their next +24h cycle so there is zero retry loop)
  const dueFactories = schedules
    .filter((s) => {
      if (s.status === 'Failed' || s.status === 'Syncing') return false;
      const dueByTime = !s.nextScheduledAtIso || Date.parse(s.nextScheduledAtIso) <= nowMs;
      return s.queued || dueByTime;
    })
    .sort((a, b) => {
      if (a.queued !== b.queued) return a.queued ? -1 : 1;
      const ta = a.nextScheduledAtIso ? Date.parse(a.nextScheduledAtIso) : 0;
      const tb = b.nextScheduledAtIso ? Date.parse(b.nextScheduledAtIso) : 0;
      if (ta !== tb) return ta - tb;
      return ALLOWED_FACTORIES.indexOf(a.factory) - ALLOWED_FACTORIES.indexOf(b.factory);
    });

  if (dueFactories.length === 0) {
    return { action: 'idle' };
  }

  // Enforce >= 10 minute stagger gap between successive factory sync dispatches
  if (meta.last_dispatch_at_ms > 0 && nowMs - meta.last_dispatch_at_ms < STAGGER_GAP_MS) {
    for (const s of dueFactories) {
      if (!s.queued) {
        await upsertFactorySyncScheduleD1(env, s.factory, { queued: true });
      }
    }
    return { action: 'queued_wait' };
  }

  // Pick the first due factory that actually has configured sheet sources
  const ws = await getWorkspaceStateD1(env);
  let chosen: FactoryName | null = null;
  for (const cand of dueFactories) {
    const sources = collectConfiguredSheetSourcesForFactory(ws.cuttingSheetSync, cand.factory);
    if (sources.length > 0) {
      chosen = cand.factory;
      break;
    }
    // No links configured for this factory: advance its schedule +24h quietly
    await upsertFactorySyncScheduleD1(env, cand.factory, {
      status: 'Waiting',
      queued: false,
      nextScheduledAtIso: new Date(nowMs + CYCLE_REPEAT_MS).toISOString(),
    });
  }

  if (!chosen) {
    return { action: 'skipped' };
  }

  // Mark remaining due factories as queued so they wait sequentially (+10m apart)
  for (const other of dueFactories) {
    if (other.factory !== chosen && !other.queued) {
      await upsertFactorySyncScheduleD1(env, other.factory, { queued: true });
    }
  }

  const started = await startSyncJobWorker(env, {
    targetFactory: chosen,
    trigger: 'Auto',
    force: false,
  });
  if (!started.ok || !started.job) {
    return { action: 'skipped', factory: chosen };
  }

  await updateSyncSchedulerMetaD1(env, {
    last_dispatch_at_ms: nowMs,
    last_scheduled_factory: chosen,
    updated_at: nowIso,
  });

  // Execute the initial Phase A fetch/hash step immediately in the same cron invocation
  await stepSyncJobWorker(env, { jobId: started.job.jobId });
  return { action: 'started', factory: chosen, jobId: started.job.jobId };
}

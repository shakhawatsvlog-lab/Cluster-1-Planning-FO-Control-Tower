import { Buffer } from 'node:buffer';
import type {
  DailyCuttingEntry,
  FactoryName,
  PlanningRecord,
} from '../shared/plannerTypes.ts';
import type {
  CuttingSheetSyncConfig,
  CuttingSheetSyncLog,
  CuttingSheetSyncMode,
  FactorySyncStatusMap,
  NormalizedProductionRow,
  ProductionSyncSummary,
  SheetValidationIssue,
  SyncJobProgressSnapshot,
} from '../shared/cuttingSheetTypes.ts';
import type { RecordSheetPatch } from '../server/workspaceLogic.ts';
import {
  aggregateChunkDeltasToParsedResult,
  buildRecordLookupIndex,
  collectConfiguredSheetSources,
  fastBufferHashHex,
  fetchSheetPayload,
  mergeProductionRowsList,
  parseOnlineCuttingSheetCsv,
  parseXlsxSheetNamesLightweight,
  parseXlsxSingleSheetSubset,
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
  getLatestSyncJobRowD1,
  getSyncJobRowD1,
  getSyncJobStagingRowBySeqD1,
  getSyncJobStagingRowsByKindAndSourceD1,
  getSyncJobStagingRowsByKindD1,
  getWorkspaceStateD1,
  reopenFailedSyncJobD1,
  updateSyncJobProgressD1,
  upsertSyncJobStagingRowsD1,
  type SyncJobDbRow,
  type SyncJobStagingDbRow,
} from './d1Store.ts';
import {
  MAX_UPLOAD_BYTES,
  assertSafeExternalUrlWorker,
  toSafeClientErrorWorker,
} from './workerSecurity.ts';

const CSV_BATCH_ROW_LIMIT = 120;
const XLSX_B64_PART_CHARS = 400_000;
const STEP_LEASE_MS = 45_000;

interface SyncJobContext {
  syncMode: CuttingSheetSyncMode;
  referenceDateIso: string;
  prevSourceHashes: Record<string, string>;
  prevLastContentHash: string;
  records: SyncRecordCompact[];
}

interface SourceRuntimeState {
  status: 'pending' | 'unchanged' | 'parsing' | 'done';
  format: 'csv' | 'xlsx' | null;
  totalChunks: number;
  sheetNames?: string[];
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

function toProgressSnapshot(row: SyncJobDbRow): SyncJobProgressSnapshot {
  let runtime: SyncJobRuntimeState | null = null;
  try {
    runtime = JSON.parse(row.state_json) as SyncJobRuntimeState;
  } catch {
    runtime = null;
  }

  const currentSource = runtime?.sources?.[row.current_source_index] ?? null;
  const totalStagedRows = (runtime?.sourceStates ?? []).reduce(
    (sum, s) => sum + (s.stagedRowsCount || 0),
    0
  );
  const totalMatchedRows = (runtime?.sourceStates ?? []).reduce(
    (sum, s) => sum + (s.matchedRows || 0),
    0
  );

  return {
    jobId: row.id,
    status: row.status,
    trigger: row.trigger_type,
    force: Boolean(row.force),
    phase: row.phase,
    totalSources: row.total_sources,
    processedSources: row.processed_sources,
    currentSourceIndex: row.current_source_index,
    currentSourceLabel:
      row.phase === 'commit'
        ? 'Finalizing & Committing to D1'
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
  };
}

function advanceCursorToNextSource(
  runtime: SyncJobRuntimeState,
  currentSourceIdx: number
): {
  nextSourceIndex: number;
  nextChunkIndex: number;
  nextPhase: 'fetch' | 'parse' | 'commit';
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
  // Find next source not yet marked done/unchanged
  for (let i = nextSequential; i < runtime.sources.length; i++) {
    const st = runtime.sourceStates[i];
    if (!st || st.status === 'pending' || st.status === 'parsing') {
      return {
        nextSourceIndex: i,
        nextChunkIndex: 0,
        nextPhase: st?.status === 'parsing' ? 'parse' : 'fetch',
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
  error?: string;
}> {
  const nowMs = Date.now();
  const nowIso = new Date(nowMs).toISOString();

  // Enforce non-overlapping running job lock in D1
  const active = await findActiveSyncJobD1(env, nowMs);
  if (active) {
    if (options?.resumeJobId && active.id === options.resumeJobId && active.step_lock_until <= nowMs) {
      return {
        ok: true,
        resumed: true,
        job: toProgressSnapshot(active),
      };
    }
    return {
      ok: false,
      statusCode: 409,
      activeConflict: true,
      job: toProgressSnapshot(active),
      error:
        'A sheet synchronization job is already running. Please wait for it to finish or cancel it first.',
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
    const updatedRow = await getSyncJobRowD1(env, existing.id);
    return {
      ok: true,
      resumed: true,
      job: updatedRow ? toProgressSnapshot(updatedRow) : toProgressSnapshot(existing),
    };
  }

  await cleanupOldSyncJobsD1(env);

  const state = await getWorkspaceStateD1(env);
  const cfg = state.cuttingSheetSync;
  const sources = collectConfiguredSheetSources(cfg);

  if (sources.length === 0) {
    return {
      ok: false,
      statusCode: 400,
      error: 'No online cutting, output, or packing sheet URL configured yet.',
    };
  }

  const compactRecords: SyncRecordCompact[] = state.records.map((r) => ({
    id: r.id,
    factory: r.factory,
    line: r.line,
    pgNumber: r.pgNumber,
    style: r.style,
    isManualRunning: r.isManualRunning,
    orderStatus: r.orderStatus,
  }));

  const context: SyncJobContext = {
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
  };

  const jobId = `SJ-${nowMs.toString(36).toUpperCase()}-${Math.random()
    .toString(36)
    .slice(2, 6)
    .toUpperCase()}`;

  const row: SyncJobDbRow = {
    id: jobId,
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
  return {
    ok: true,
    resumed: false,
    job: toProgressSnapshot(row),
  };
}

export async function getSyncJobStatusWorker(
  env: WorkerEnv,
  jobId?: string | null
): Promise<SyncJobProgressSnapshot | null> {
  const row = jobId ? await getSyncJobRowD1(env, jobId) : await getLatestSyncJobRowD1(env);
  return row ? toProgressSnapshot(row) : null;
}

export async function cancelSyncJobWorker(
  env: WorkerEnv,
  jobId: string
): Promise<{ ok: boolean; job?: SyncJobProgressSnapshot; error?: string }> {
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
    error_message: 'Sync cancelled by admin. Existing data preserved.',
  });
  await cleanupSyncJobStagingD1(env, jobId);
  const updated = await getSyncJobRowD1(env, jobId);
  return { ok: true, job: updated ? toProgressSnapshot(updated) : undefined };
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
  const nowMs = Date.now();
  let job = await getSyncJobRowD1(env, params.jobId);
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
    };
  }
  if (job.status === 'cancelled') {
    return {
      ok: false,
      statusCode: 409,
      done: true,
      error: 'Sync job was cancelled.',
      job: toProgressSnapshot(job),
    };
  }
  if (job.status === 'failed') {
    if (params.resume) {
      await reopenFailedSyncJobD1(env, job.id, nowMs);
      const reopened = await getSyncJobRowD1(env, job.id);
      if (!reopened) {
        return { ok: false, statusCode: 404, done: true, error: 'Sync job disappeared.' };
      }
      job = reopened;
    } else {
      return {
        ok: false,
        statusCode: 409,
        done: false,
        canResume: true,
        error: job.error_message || 'Previous batch failed. Click Resume to continue.',
        job: toProgressSnapshot(job),
      };
    }
  }

  const leased = await acquireSyncJobStepLeaseD1(env, job.id, nowMs, STEP_LEASE_MS);
  if (!leased) {
    const latest = await getSyncJobRowD1(env, job.id);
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
    await updateSyncJobProgressD1(env, job.id, {
      status: 'failed',
      error_message: 'Corrupt sync job metadata. Existing production data untouched.',
      lock_until: 0,
      step_lock_until: 0,
      updated_at: errIso,
    });
    const failedRow = await getSyncJobRowD1(env, job.id);
    return {
      ok: false,
      statusCode: 500,
      done: false,
      canResume: false,
      error: 'Corrupt sync job metadata.',
      job: failedRow ? toProgressSnapshot(failedRow) : undefined,
    };
  }

  try {
    // =========================================================================
    // PHASE C: VALIDATE & COMMIT TO D1 ATOMICALLY
    // =========================================================================
    if (job.phase === 'commit' || job.current_source_index >= runtime.sources.length) {
      const commitIso = new Date().toISOString();
      await updateSyncJobProgressD1(env, job.id, {
        status: 'committing',
        phase: 'commit',
        updated_at: commitIso,
      });

      const stagedDeltaRows = await getSyncJobStagingRowsByKindD1(env, job.id, 'parsed_delta');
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
        const nextState = await applySyncedCuttingDataD1(env, {
          replaceSheetEntries: false,
          syncPatch: {
            lastCheckedAtIso: commitIso,
            lastStatus: 'Success',
            lastMessage: `Checked at ${commitIso.slice(11, 16)} UTC — All linked sheets up to date (${(await getWorkspaceStateD1(env)).cuttingSheetSync.lastMatchedCount} PGs).`,
          },
        });
        await updateSyncJobProgressD1(env, job.id, {
          status: 'completed',
          phase: 'commit',
          completed_steps: job.completed_steps + 1,
          estimated_total_steps: job.completed_steps + 1,
          lock_until: 0,
          step_lock_until: 0,
          updated_at: commitIso,
          completed_at: commitIso,
        });
        await cleanupSyncJobStagingD1(env, job.id);
        const doneRow = await getSyncJobRowD1(env, job.id);
        return {
          ok: true,
          done: true,
          job: doneRow ? toProgressSnapshot(doneRow) : undefined,
          result: {
            updated: false,
            message: nextState.cuttingSheetSync.lastMessage,
            records: nextState.records,
            cuttingEntries: nextState.cuttingEntries,
            productionRows: nextState.productionRows ?? [],
            syncSummary: nextState.cuttingSheetSync.productionSyncSummary,
            cuttingSheetSync: nextState.cuttingSheetSync,
          },
        };
      }

      // Assemble per-source parsed results cleanly using chunk aggregator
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
      const scopedFactories = new Set<FactoryName>();
      const updatedFactories = new Set<FactoryName>();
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
        recordById.set(r.id, r);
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
          // Strict row integrity validation before commit
          if (!prow.key || !/^\d{4}-\d{2}-\d{2}$/.test(prow.dateIso)) continue;
          if (
            (prow.cuttingQty !== null && (!Number.isFinite(prow.cuttingQty) || prow.cuttingQty < 0)) ||
            (prow.outputQty !== null && (!Number.isFinite(prow.outputQty) || prow.outputQty < 0)) ||
            (prow.packingQty !== null && (!Number.isFinite(prow.packingQty) || prow.packingQty < 0))
          ) {
            continue;
          }
          collectedAllProdRows.push(prow);
        }
        for (const uh of parsed.unmappedHeaders) {
          if (!collectedUnmappedHeaders.includes(uh)) collectedUnmappedHeaders.push(uh);
        }
        for (const vi of parsed.validationIssues) {
          if (collectedValidationIssues.length < 100) collectedValidationIssues.push(vi);
        }

        if (
          src.sheetRole === 'cutting' &&
          src.defaultFactory &&
          (parsed.entries.length > 0 || parsed.recordUpdates.length > 0)
        ) {
          scopedFactories.add(src.defaultFactory);
        }

        for (const upd of parsed.recordUpdates) {
          const key = upd.primaryRecordId || upd.recordIds[0] || '';
          if (!key) continue;
          const matchedRec = recordById.get(key);
          if (matchedRec) updatedFactories.add(matchedRec.factory);

          const prev = mergedUpdatesMap.get(key);
          if (prev) {
            for (const rid of upd.recordIds) prev.recordIds.add(rid);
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
              recordIds: new Set(upd.recordIds),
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
          scopedFactories.add(entry.factory);
          updatedFactories.add(entry.factory);
          const existing = mergedByRecordId.get(entry.recordId);
          if (!existing || entry.dateIso > existing.dateIso) {
            mergedByRecordId.set(entry.recordId, { ...entry });
          } else if (entry.dateIso === existing.dateIso) {
            existing.cuttingQty = Math.max(existing.cuttingQty, entry.cuttingQty);
          }
        }

        if (src.defaultFactory) {
          const facEntries = parsed.entries.filter((e) => e.factory === src.defaultFactory);
          const facQty = facEntries.reduce((sum, e) => sum + e.cuttingQty, 0);
          const facOutUpdates = parsed.recordUpdates.filter(
            (u) => u.outputQty !== undefined && u.outputQty !== null
          );
          const facOutQty = facOutUpdates.reduce((sum, u) => sum + (u.outputQty || 0), 0);
          const facPackUpdates = parsed.recordUpdates.filter(
            (u) => u.packingQty !== undefined && u.packingQty !== null
          );
          const facPackQty = facPackUpdates.reduce((sum, u) => sum + (u.packingQty || 0), 0);
          const prevFacStatus = factoryStatusesPatch[src.defaultFactory];
          if (src.sheetRole === 'output' && prevFacStatus && prevFacStatus.status === 'Success') {
            factoryStatusesPatch[src.defaultFactory] = {
              ...prevFacStatus,
              lastSyncedAtIso: commitIso,
              message:
                facOutUpdates.length > 0
                  ? `${prevFacStatus.message} · Output: ${facOutUpdates.length} PGs (${facOutQty.toLocaleString()} pcs)`
                  : prevFacStatus.message,
            };
          } else if (src.sheetRole === 'packing' && prevFacStatus && prevFacStatus.status === 'Success') {
            factoryStatusesPatch[src.defaultFactory] = {
              ...prevFacStatus,
              lastSyncedAtIso: commitIso,
              message:
                facPackUpdates.length > 0
                  ? `${prevFacStatus.message} · Packing: ${facPackUpdates.length} PGs (${facPackQty.toLocaleString()} pcs)`
                  : prevFacStatus.message,
            };
          } else {
            factoryStatusesPatch[src.defaultFactory] = {
              status: facEntries.length > 0 || parsed.recordUpdates.length > 0 ? 'Success' : 'Error',
              lastSyncedAtIso: commitIso,
              entriesCount: facEntries.length,
              totalQty: facQty,
              message:
                facEntries.length > 0
                  ? `Latest PG cut: ${facEntries.length} PGs (${facQty.toLocaleString()} pcs)`
                  : facOutUpdates.length > 0
                    ? `Collected Output Qty for ${facOutUpdates.length} PG(s) (${facOutQty.toLocaleString()} pcs)`
                    : facPackUpdates.length > 0
                      ? `Collected Packing Qty for ${facPackUpdates.length} PG(s) (${facPackQty.toLocaleString()} pcs)`
                      : parsed.recordUpdates.length > 0
                        ? `Updated Order Qty & Target for ${parsed.recordUpdates.length} PG(s)`
                        : 'No PG# cutting, output, packing, or order qty found yet',
            };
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
      const canReplaceEntries = syncedEntries.length > 0 && scopedFactories.size > 0;
      const hasAnyUpdate = canReplaceEntries || recordUpdates.length > 0;
      const factoryScopeLabel = Array.from(updatedFactories).join(', ') || 'Master Plan';

      const outputUpdates = recordUpdates.filter((u) => u.outputQty !== undefined && u.outputQty !== null);
      const outputBatchQty = outputUpdates.reduce((sum, u) => sum + (u.outputQty || 0), 0);
      const packingUpdates = recordUpdates.filter((u) => u.packingQty !== undefined && u.packingQty !== null);
      const packingBatchQty = packingUpdates.reduce((sum, u) => sum + (u.packingQty || 0), 0);

      let summaryMsg = '';
      if (syncedEntries.length > 0 || recordUpdates.length > 0) {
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
        summaryMsg = `Synced ${parts.join(' · ')} across ${factoryScopeLabel} in ${job.completed_steps + 1} batches.${
          totalUnmatched > 0 ? ` ${totalUnmatched} PG#/tab(s) not in Master Plan.` : ''
        }`;
      } else if (mergedProdRows.length > 0) {
        summaryMsg = `Synced ${mergedProdRows.length} production rows cleanly in ${job.completed_steps + 1} batches.`;
      } else if (totalUnmatched > 0) {
        summaryMsg = `Connected to sheet, but 0 of ${totalUnmatched} PG# rows matched Master Plan (${allSamples.slice(0, 3).join(', ')}).`;
      } else {
        summaryMsg = 'Connected to sheet, but no PG# cutting, output, packing, or order qty rows were found yet.';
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

      const nextState = await applySyncedCuttingDataD1(env, {
        syncedEntries: canReplaceEntries ? syncedEntries : undefined,
        replaceSheetEntries: canReplaceEntries,
        scopedFactories: Array.from(scopedFactories),
        recordUpdates,
        productionRows: mergedProdRows,
        replaceProductionRows: runtime.sourceErrors.length === 0,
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
      });

      await updateSyncJobProgressD1(env, job.id, {
        status: 'completed',
        phase: 'commit',
        completed_steps: job.completed_steps + 1,
        estimated_total_steps: job.completed_steps + 1,
        lock_until: 0,
        step_lock_until: 0,
        updated_at: commitIso,
        completed_at: commitIso,
        state_json: JSON.stringify(runtime),
      });
      await cleanupSyncJobStagingD1(env, job.id);

      const doneRow = await getSyncJobRowD1(env, job.id);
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

      // Skip parsing only if !force AND hash matches AND we haven't detected a diff in another source
      if (
        !runtime.forceReparseRemaining &&
        ctx.prevSourceHashes[src.sourceKey] &&
        ctx.prevSourceHashes[src.sourceKey] === sourceHash
      ) {
        srcState.status = 'unchanged';
        srcState.sourceHash = sourceHash;
        const cursor = advanceCursorToNextSource(runtime, srcIdx);
        await updateSyncJobProgressD1(env, job.id, {
          phase: cursor.nextPhase,
          processed_sources: job.processed_sources + 1,
          current_source_index: cursor.nextSourceIndex,
          current_chunk_index: cursor.nextChunkIndex,
          completed_steps: job.completed_steps + 1,
          step_lock_until: 0,
          lock_until: Date.now() + 60_000,
          updated_at: stepIso,
          state_json: JSON.stringify(runtime),
        });
        const updatedRow = await getSyncJobRowD1(env, job.id);
        return { ok: true, done: false, job: updatedRow ? toProgressSnapshot(updatedRow) : undefined };
      }

      // If any earlier source was marked unchanged while !force, queue it for full staging so D1 commit stays complete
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
          job_id: job.id,
          seq: getStagingSeqRawCsv(srcIdx, cIdx),
          kind: 'raw_csv_chunk',
          source_index: srcIdx,
          payload_json: chunkText,
          created_at: stepIso,
        }));
        await upsertSyncJobStagingRowsD1(env, stagingRows);

        srcState.format = 'csv';
        srcState.sourceHash = sourceHash;
        srcState.totalChunks = sliced.chunks.length;
        srcState.status = sliced.chunks.length > 0 ? 'parsing' : 'done';

        const extraSteps = Math.max(0, sliced.chunks.length - 1);
        if (sliced.chunks.length === 0) {
          const cursor = advanceCursorToNextSource(runtime, srcIdx);
          await updateSyncJobProgressD1(env, job.id, {
            phase: cursor.nextPhase,
            processed_sources: job.processed_sources + 1,
            current_source_index: cursor.nextSourceIndex,
            current_chunk_index: cursor.nextChunkIndex,
            completed_steps: job.completed_steps + 1,
            estimated_total_steps: job.estimated_total_steps + extraSteps,
            step_lock_until: 0,
            lock_until: Date.now() + 60_000,
            updated_at: stepIso,
            state_json: JSON.stringify(runtime),
          });
        } else {
          await updateSyncJobProgressD1(env, job.id, {
            phase: 'parse',
            current_chunk_index: 0,
            completed_steps: job.completed_steps + 1,
            estimated_total_steps: job.estimated_total_steps + extraSteps,
            step_lock_until: 0,
            lock_until: Date.now() + 60_000,
            updated_at: stepIso,
            state_json: JSON.stringify(runtime),
          });
        }

        const updatedRow = await getSyncJobRowD1(env, job.id);
        return { ok: true, done: false, job: updatedRow ? toProgressSnapshot(updatedRow) : undefined };
      }

      // XLSX workbook: inspect sheet names ONLY (<1ms CPU), stage raw base64 parts cleanly
      const sheetNames = parseXlsxSheetNamesLightweight(fetched.buffer);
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
      await upsertSyncJobStagingRowsD1(env, stagingParts);

      srcState.format = 'xlsx';
      srcState.sourceHash = sourceHash;
      srcState.sheetNames = sheetNames;
      srcState.totalChunks = sheetNames.length;
      srcState.status = sheetNames.length > 0 ? 'parsing' : 'done';

      const extraSteps = Math.max(0, sheetNames.length - 1);
      if (sheetNames.length === 0) {
        const cursor = advanceCursorToNextSource(runtime, srcIdx);
        await updateSyncJobProgressD1(env, job.id, {
          phase: cursor.nextPhase,
          processed_sources: job.processed_sources + 1,
          current_source_index: cursor.nextSourceIndex,
          current_chunk_index: cursor.nextChunkIndex,
          completed_steps: job.completed_steps + 1,
          estimated_total_steps: job.estimated_total_steps + extraSteps,
          step_lock_until: 0,
          lock_until: Date.now() + 60_000,
          updated_at: stepIso,
          state_json: JSON.stringify(runtime),
        });
      } else {
        await updateSyncJobProgressD1(env, job.id, {
          phase: 'parse',
          current_chunk_index: 0,
          completed_steps: job.completed_steps + 1,
          estimated_total_steps: job.estimated_total_steps + extraSteps,
          step_lock_until: 0,
          lock_until: Date.now() + 60_000,
          updated_at: stepIso,
          state_json: JSON.stringify(runtime),
        });
      }
      const updatedRow = await getSyncJobRowD1(env, job.id);
      return { ok: true, done: false, job: updatedRow ? toProgressSnapshot(updatedRow) : undefined };
    }

    // =========================================================================
    // PHASE B: PARSE ONE BOUNDED CHUNK (<=120 CSV ROWS OR 1 XLSX SHEET)
    // =========================================================================
    const srcIdx = job.current_source_index;
    const chunkIdx = job.current_chunk_index;
    const src = runtime.sources[srcIdx];
    const srcState = runtime.sourceStates[srcIdx];
    const stepIso = new Date().toISOString();
    const recordIndex = buildRecordLookupIndex(ctx.records);

    let parsedChunk: ParsedSheetResult;
    if (srcState.format === 'xlsx') {
      const targetSheet = srcState.sheetNames?.[chunkIdx];
      if (!targetSheet) {
        throw new Error(`Missing worksheet cursor ${chunkIdx} for ${src.label}.`);
      }
      const parts = await getSyncJobStagingRowsByKindAndSourceD1(
        env,
        job.id,
        'xlsx_b64_part',
        srcIdx
      );
      if (parts.length === 0) {
        throw new Error(`Staged workbook payload missing for ${src.label}.`);
      }
      const buffer = Buffer.from(parts.map((p) => p.payload_json).join(''), 'base64');
      parsedChunk = parseXlsxSingleSheetSubset({
        buffer,
        sheetNames: [targetSheet],
        records: ctx.records,
        referenceDateIso: ctx.referenceDateIso,
        syncMode: ctx.syncMode,
        defaultFactory: src.defaultFactory ?? null,
        sourceLabel: `${src.label} ${src.url}`,
        sheetRole: src.sheetRole,
        recordIndex,
      });
    } else {
      const rawChunkRow = await getSyncJobStagingRowBySeqD1(
        env,
        job.id,
        getStagingSeqRawCsv(srcIdx, chunkIdx)
      );
      if (!rawChunkRow) {
        throw new Error(`Staged CSV batch ${chunkIdx + 1} missing for ${src.label}.`);
      }
      parsedChunk = parseOnlineCuttingSheetCsv({
        csvText: rawChunkRow.payload_json,
        records: ctx.records,
        referenceDateIso: ctx.referenceDateIso,
        syncMode: ctx.syncMode,
        defaultFactory: src.defaultFactory,
        sheetLabel: src.label,
        sheetRole: src.sheetRole,
        recordIndex,
      });
    }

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

    await upsertSyncJobStagingRowsD1(env, [
      {
        job_id: job.id,
        seq: getStagingSeqParsedDelta(srcIdx, chunkIdx),
        kind: 'parsed_delta',
        source_index: srcIdx,
        payload_json: JSON.stringify(deltaRecord),
        created_at: stepIso,
      },
    ]);

    srcState.matchedRows += parsedChunk.matchedRows;
    srcState.unmatchedCount += parsedChunk.unmatchedCount;
    srcState.stagedRowsCount += parsedChunk.productionRows.length;

    const nextChunkIdx = chunkIdx + 1;
    if (nextChunkIdx >= srcState.totalChunks) {
      srcState.status = 'done';
      if (srcState.format === 'xlsx') {
        await deleteSyncJobStagingForSourceD1(env, job.id, 'xlsx_b64_part', srcIdx);
      } else {
        await deleteSyncJobStagingForSourceD1(env, job.id, 'raw_csv_chunk', srcIdx);
      }
      const cursor = advanceCursorToNextSource(runtime, srcIdx);
      await updateSyncJobProgressD1(env, job.id, {
        phase: cursor.nextPhase,
        processed_sources: job.processed_sources + 1,
        current_source_index: cursor.nextSourceIndex,
        current_chunk_index: cursor.nextChunkIndex,
        completed_steps: job.completed_steps + 1,
        step_lock_until: 0,
        lock_until: Date.now() + 60_000,
        updated_at: stepIso,
        state_json: JSON.stringify(runtime),
      });
    } else {
      await updateSyncJobProgressD1(env, job.id, {
        phase: 'parse',
        current_chunk_index: nextChunkIdx,
        completed_steps: job.completed_steps + 1,
        step_lock_until: 0,
        lock_until: Date.now() + 60_000,
        updated_at: stepIso,
        state_json: JSON.stringify(runtime),
      });
    }

    const updatedRow = await getSyncJobRowD1(env, job.id);
    return {
      ok: true,
      done: false,
      job: updatedRow ? toProgressSnapshot(updatedRow) : undefined,
    };
  } catch (err) {
    // Pause job cleanly at the failed batch cursor; NEVER touch valid committed D1 workspace_state!
    const safeMsg = toSafeClientErrorWorker(err, 'Batch step failed while syncing online sheet.');
    const srcLabel = runtime.sources?.[job.current_source_index]?.label || 'Online Sheet';
    const fullErr = `${srcLabel} (Batch ${job.completed_steps + 1}): ${safeMsg}`;
    if (!runtime.sourceErrors.includes(fullErr)) {
      runtime.sourceErrors.push(fullErr);
    }
    const errIso = new Date().toISOString();
    await updateSyncJobProgressD1(env, job.id, {
      status: 'failed',
      error_message: fullErr,
      lock_until: 0,
      step_lock_until: 0,
      updated_at: errIso,
      state_json: JSON.stringify(runtime),
    });
    const failedRow = await getSyncJobRowD1(env, job.id);
    return {
      ok: false,
      statusCode: 500,
      done: false,
      canResume: true,
      error: fullErr,
      job: failedRow ? toProgressSnapshot(failedRow) : undefined,
    };
  }
}

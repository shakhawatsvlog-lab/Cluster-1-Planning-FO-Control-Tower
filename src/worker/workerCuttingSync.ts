import type { Buffer } from 'node:buffer';
import type { FactoryName } from '../shared/plannerTypes.ts';
import {
  importCuttingFileBufferCore,
  type CuttingSheetSyncDeps,
} from '../server/cuttingSheetCore.ts';
import type { WorkerEnv } from './cfTypes.ts';
import { applySyncedCuttingDataD1, getWorkspaceStateD1 } from './d1Store.ts';
import { runStaggeredCronTickWorker } from './workerBatchSync.ts';
import { MAX_UPLOAD_BYTES, assertSafeExternalUrlWorker } from './workerSecurity.ts';

function buildWorkerSyncDeps(env: WorkerEnv): CuttingSheetSyncDeps {
  return {
    getState: () => getWorkspaceStateD1(env),
    applySynced: (params) => applySyncedCuttingDataD1(env, params),
    assertUrlSafe: assertSafeExternalUrlWorker,
    maxUploadBytes: MAX_UPLOAD_BYTES,
    preferCsv: true,
  };
}

export async function importCuttingFileBufferWorker(
  env: WorkerEnv,
  params: {
    fileName: string;
    buffer?: Buffer;
    csvText?: string;
    defaultFactory?: FactoryName | null;
  }
) {
  return importCuttingFileBufferCore(params, buildWorkerSyncDeps(env));
}

export async function runScheduledCuttingSheetCheckWorker(env: WorkerEnv): Promise<void> {
  await runStaggeredCronTickWorker(env);
}

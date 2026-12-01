import type { FactoryName } from './plannerTypes.ts';

export type CuttingSheetSyncMode = 'auto' | 'daily_rows' | 'cumulative_pg';

export type FactorySheetUrlMap = Partial<Record<FactoryName, string>>;

export interface FactorySyncStatus {
  status: 'Idle' | 'Success' | 'Error';
  lastSyncedAtIso: string | null;
  entriesCount: number;
  totalQty: number;
  message: string;
}

export type FactorySyncStatusMap = Partial<Record<FactoryName, FactorySyncStatus>>;

export interface CuttingSheetSyncLog {
  id: string;
  syncedAtIso: string;
  trigger: 'Auto' | 'Manual' | 'Upload';
  status: 'Updated' | 'Up to Date' | 'Error';
  matchedRows: number;
  unmatchedCount: number;
  totalQty: number;
  message: string;
  sampleUnmatched?: string[];
}

export type CuttingSheetLinkRole = 'cutting' | 'output' | 'packing';
export type CuttingSheetLinkScope = 'combined' | FactoryName;

export type SheetValidationIssueReason =
  | 'missing_date'
  | 'unmapped_header'
  | 'invalid_number'
  | 'duplicate_or_merged';

export interface SheetValidationIssue {
  id: string;
  sheetLabel: string;
  role: CuttingSheetLinkRole;
  rowNumber: number;
  columnName?: string;
  reason: SheetValidationIssueReason;
  message: string;
  rawSnippet?: string;
}

export interface NormalizedProductionRow {
  key: string; // `${dateIso}_${line}_${style}_${po}`
  dateIso: string; // YYYY-MM-DD
  factory: FactoryName | '';
  line: string; // trimmed + uppercase
  style: string; // trimmed + uppercase
  po: string; // trimmed + uppercase
  pgNumber: string;
  cuttingQty: number | null;
  outputQty: number | null;
  packingQty: number | null;
  rowHash: string;
  updatedAtIso: string;
}

export interface ProductionSyncSummary {
  lastSyncedAtIso: string | null;
  autoSyncEnabled: boolean;
  totalRows: number;
  cuttingRowCount: number;
  outputRowCount: number;
  packingRowCount: number;
  totalCuttingQty: number;
  totalOutputQty: number;
  totalPackingQty: number;
  addedCount: number;
  editedCount: number;
  deletedCount: number;
  unchangedCount: number;
  unmappedHeaders: string[];
  validationIssues: SheetValidationIssue[];
}

export const DEFAULT_PRODUCTION_SYNC_SUMMARY: ProductionSyncSummary = {
  lastSyncedAtIso: null,
  autoSyncEnabled: false,
  totalRows: 0,
  cuttingRowCount: 0,
  outputRowCount: 0,
  packingRowCount: 0,
  totalCuttingQty: 0,
  totalOutputQty: 0,
  totalPackingQty: 0,
  addedCount: 0,
  editedCount: 0,
  deletedCount: 0,
  unchangedCount: 0,
  unmappedHeaders: [],
  validationIssues: [],
};

export interface CuttingSheetSyncConfig {
  enabled: boolean;
  sheetUrl: string;
  factoryUrls: FactorySheetUrlMap;
  outputSheetUrl: string;
  outputFactoryUrls: FactorySheetUrlMap;
  packingSheetUrl: string;
  packingFactoryUrls: FactorySheetUrlMap;
  factoryStatuses: FactorySyncStatusMap;
  syncMode: CuttingSheetSyncMode;
  intervalMinutes: number;
  lastCheckedAtIso: string | null;
  lastUpdatedAtIso: string | null;
  lastStatus: 'Idle' | 'Success' | 'Error';
  lastMessage: string;
  lastContentHash: string;
  sourceHashes?: Record<string, string>;
  lastMatchedCount: number;
  lastUnmatchedCount: number;
  lastTotalQty: number;
  lastOutputMatchedCount?: number;
  lastOutputTotalQty?: number;
  lastPackingMatchedCount?: number;
  lastPackingTotalQty?: number;
  productionSyncSummary?: ProductionSyncSummary;
  logs: CuttingSheetSyncLog[];
}

export const DEFAULT_CUTTING_SHEET_CONFIG: CuttingSheetSyncConfig = {
  enabled: false,
  sheetUrl: '',
  factoryUrls: {},
  outputSheetUrl: '',
  outputFactoryUrls: {},
  packingSheetUrl: '',
  packingFactoryUrls: {},
  factoryStatuses: {},
  syncMode: 'auto',
  intervalMinutes: 1440,
  lastCheckedAtIso: null,
  lastUpdatedAtIso: null,
  lastStatus: 'Idle',
  lastMessage: 'No online cutting sheet linked yet.',
  lastContentHash: '',
  sourceHashes: {},
  lastMatchedCount: 0,
  lastUnmatchedCount: 0,
  lastTotalQty: 0,
  lastOutputMatchedCount: 0,
  lastOutputTotalQty: 0,
  lastPackingMatchedCount: 0,
  lastPackingTotalQty: 0,
  productionSyncSummary: { ...DEFAULT_PRODUCTION_SYNC_SUMMARY },
  logs: [],
};

export const CUTTING_SYNC_INTERVAL_OPTIONS: Array<{ value: number; label: string }> = [
  { value: 1440, label: 'Auto-Sync: Factory Staggered (10m gap · 1x/day cycle + Manual Sync)' },
];

export type FactorySyncRunStatus = 'Waiting' | 'Syncing' | 'Success' | 'Failed';

export interface FactorySyncScheduleState {
  factory: FactoryName;
  status: FactorySyncRunStatus;
  lastSuccessAtIso: string | null;
  lastAttemptAtIso: string | null;
  nextScheduledAtIso: string | null;
  queued: boolean;
  rowsProcessed: number;
  lastError: string | null;
  activeJobId: string | null;
}

export interface SyncStepDiagnostic {
  jobId: string;
  targetFactory: FactoryName;
  phase: SyncJobPhase;
  sourceLabel: string;
  batchNumber: number;
  rowsProcessed: number;
  result: 'ok' | 'unchanged' | 'paused' | 'failed';
  error?: string;
  wallMs: number;
  d1Ms: number;
  cpuTimeAvailable: false;
  recordedAtIso: string;
}

export type SyncJobPhase = 'fetch' | 'client_xlsx' | 'parse' | 'commit';
export type SyncJobStatus = 'running' | 'committing' | 'completed' | 'failed' | 'cancelled';

export interface SyncJobProgressSnapshot {
  jobId: string;
  targetFactory: FactoryName;
  status: SyncJobStatus;
  trigger: 'Auto' | 'Manual';
  force: boolean;
  phase: SyncJobPhase;
  totalSources: number;
  processedSources: number;
  currentSourceIndex: number;
  currentSourceLabel: string;
  completedSteps: number;
  estimatedTotalSteps: number;
  stagedRowsCount: number;
  matchedRowsCount: number;
  errorMessage?: string | null;
  canResume: boolean;
  startedAtIso: string;
  updatedAtIso: string;
  completedAtIso?: string | null;
  sourceErrors?: string[];
  requiresClientXlsxExtract?: boolean;
  clientXlsxSourceIndex?: number;
  clientXlsxPartsCount?: number;
  clientXlsxSourceLabel?: string;
  lastStepWallMs?: number;
  lastStepD1Ms?: number;
  lastStepRowsProcessed?: number;
  cpuTimeAvailable: boolean;
  stepDiagnostics?: SyncStepDiagnostic[];
}

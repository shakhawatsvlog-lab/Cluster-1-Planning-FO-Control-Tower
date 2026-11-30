import { ALLOWED_FACTORIES } from '../shared/plannerTypes.ts';
import type {
  EstimatedOutputStatus,
  FactoryName,
  LineLifecycleStage,
  MasterPlanMeta,
  OrderStatus,
  OutputStatus,
  PackingStatus,
  PublicFoNeededResponse,
  PublicFoNeededRow,
  PublicMasterPlanRecord,
  PublicMasterPlanResponse,
  StyleClassification,
} from '../shared/plannerTypes.ts';

export const MASTER_PLAN_OFFLINE_DB_NAME = 'alex_public_master_plan_offline_v1';
export const MASTER_PLAN_OFFLINE_DB_VERSION = 1;

const STORE_FACTORY_SNAPSHOTS = 'factorySnapshots';
const STORE_FO_NEEDED = 'foNeededSnapshots';
const STORE_APP_META = 'appMeta';

const FO_NEEDED_KEY = 'latest';
const APP_META_KEY = 'state';

export interface CachedFactoryMasterPlanSnapshot {
  selectedFactory: FactoryName;
  meta: MasterPlanMeta;
  records: PublicMasterPlanRecord[];
  availableFactories: FactoryName[];
  referenceDateIso: string;
  branding: {
    companyName: string;
    portalTitle: string;
  };
  cuttingSheetSummary?: PublicMasterPlanResponse['cuttingSheetSummary'];
  updatedAtIso: string;
  cachedAtIso: string;
  cachedAtMs: number;
}

export interface CachedPublicFoNeededSnapshot {
  id: typeof FO_NEEDED_KEY;
  data: PublicFoNeededResponse;
  updatedAtIso: string;
  cachedAtIso: string;
  cachedAtMs: number;
}

export interface MasterPlanOfflineMetaRecord {
  id: typeof APP_META_KEY;
  lastSelectedFactory: FactoryName | null;
  availableFactories: FactoryName[];
  latestUpdatedAtIso: string | null;
  lastCachedAtIso: string | null;
  lastCachedAtMs: number | null;
}

const VALID_FACTORY_SET = new Set<string>(ALLOWED_FACTORIES);
const VALID_ORDER_STATUSES = new Set<OrderStatus>(['Open', 'Order Closed']);
const VALID_STYLE_CLASSIFICATIONS = new Set<StyleClassification>([
  'Confirmed Style',
  'Booked Allocation',
  'Open Capacity',
]);
const VALID_ESTIMATED_OUTPUT_STATUSES = new Set<EstimatedOutputStatus>([
  'available',
  'awaiting_running_end_date',
  'not_applicable',
]);
const VALID_OUTPUT_STATUSES = new Set<OutputStatus>([
  'Not Started',
  'In Progress',
  'Completed',
  'Over Output',
]);
const VALID_PACKING_STATUSES = new Set<PackingStatus>([
  'Not Started',
  'In Progress',
  'Completed',
  'Over Packed',
]);
const VALID_LIFECYCLE_STAGES = new Set<LineLifecycleStage>([
  'Order Closed',
  'Running',
  'Upcoming (Next)',
  'Queued',
]);
const VALID_RISK_TIERS = new Set<PublicMasterPlanRecord['riskTier']>([
  'plan_qty_pending',
  'critical',
  'high',
  'monitoring',
  'on_track',
  'closed',
]);

function isPlainObject(val: unknown): val is Record<string, unknown> {
  return typeof val === 'object' && val !== null && !Array.isArray(val);
}

export function isValidFactoryName(val: unknown): val is FactoryName {
  return typeof val === 'string' && VALID_FACTORY_SET.has(val);
}

function toNullableFiniteNumber(val: unknown): number | null {
  if (val === null || val === undefined) return null;
  if (typeof val === 'number' && Number.isFinite(val)) return val;
  return null;
}

function toFiniteNumber(val: unknown, fallback = 0): number {
  return typeof val === 'number' && Number.isFinite(val) ? val : fallback;
}

function toNullableString(val: unknown): string | null {
  return typeof val === 'string' ? val : null;
}

function isValidPublicMasterPlanRecord(val: unknown): val is PublicMasterPlanRecord {
  if (!isPlainObject(val)) return false;
  if (typeof val.id !== 'string' || !val.id.trim()) return false;
  if (!isValidFactoryName(val.factory)) return false;
  if (typeof val.line !== 'string' || !val.line.trim()) return false;
  if (typeof val.style !== 'string') return false;
  if (typeof val.slot !== 'number' || !Number.isFinite(val.slot)) return false;
  if (
    typeof val.lifecycleStage !== 'string' ||
    !VALID_LIFECYCLE_STAGES.has(val.lifecycleStage as LineLifecycleStage)
  ) {
    return false;
  }
  return true;
}

function sanitizePublicMasterPlanRecord(raw: PublicMasterPlanRecord): PublicMasterPlanRecord {
  const orderStatus: OrderStatus = VALID_ORDER_STATUSES.has(raw.orderStatus)
    ? raw.orderStatus
    : 'Open';
  const styleClassification: StyleClassification = VALID_STYLE_CLASSIFICATIONS.has(
    raw.styleClassification
  )
    ? raw.styleClassification
    : 'Confirmed Style';
  const estimatedOutputStatus: EstimatedOutputStatus = VALID_ESTIMATED_OUTPUT_STATUSES.has(
    raw.estimatedOutputStatus
  )
    ? raw.estimatedOutputStatus
    : 'not_applicable';
  const outputStatus: OutputStatus = VALID_OUTPUT_STATUSES.has(raw.outputStatus)
    ? raw.outputStatus
    : 'Not Started';
  const packingStatus: PackingStatus = VALID_PACKING_STATUSES.has(raw.packingStatus)
    ? raw.packingStatus
    : 'Not Started';
  const lifecycleStage: LineLifecycleStage = VALID_LIFECYCLE_STAGES.has(raw.lifecycleStage)
    ? raw.lifecycleStage
    : 'Queued';
  const riskTier: PublicMasterPlanRecord['riskTier'] = VALID_RISK_TIERS.has(raw.riskTier)
    ? raw.riskTier
    : 'monitoring';

  return {
    id: String(raw.id),
    factory: raw.factory,
    zone: typeof raw.zone === 'string' ? raw.zone : 'Main Floor',
    line: String(raw.line),
    capacityMc: toFiniteNumber(raw.capacityMc, 0),
    productCategory: typeof raw.productCategory === 'string' ? raw.productCategory : 'General',
    slot: toFiniteNumber(raw.slot, 0),
    orderStatus,
    pgNumber: typeof raw.pgNumber === 'string' ? raw.pgNumber : '—',
    style: String(raw.style),
    nextStyle: typeof raw.nextStyle === 'string' ? raw.nextStyle : '',
    styleClassification,
    styleQtyHint: toNullableFiniteNumber(raw.styleQtyHint),
    plannedQty: toNullableFiniteNumber(raw.plannedQty),
    endDateIso: toNullableString(raw.endDateIso),
    triggerDateIso: toNullableString(raw.triggerDateIso),
    newStyleOutputStartIso: toNullableString(raw.newStyleOutputStartIso),
    estimatedOutputStartIso: toNullableString(raw.estimatedOutputStartIso),
    estimatedOutputStatus,
    precedingRunningPgNumber: toNullableString(raw.precedingRunningPgNumber),
    precedingRunningEndDateIso: toNullableString(raw.precedingRunningEndDateIso),
    cuttingInputQty: toNullableFiniteNumber(raw.cuttingInputQty),
    cuttingOutputQty: toFiniteNumber(raw.cuttingOutputQty, 0),
    outputQty: toNullableFiniteNumber(raw.outputQty),
    balanceToOutput: toNullableFiniteNumber(raw.balanceToOutput),
    outputStatus,
    outputUpdatedAtIso: toNullableString(raw.outputUpdatedAtIso),
    packingQty: toNullableFiniteNumber(raw.packingQty),
    balanceToPack: toNullableFiniteNumber(raw.balanceToPack),
    packingStatus,
    packingUpdatedAtIso: toNullableString(raw.packingUpdatedAtIso),
    estimatedCuttingFinishIso: toNullableString(raw.estimatedCuttingFinishIso),
    lifecycleStage,
    actionMessage: typeof raw.actionMessage === 'string' ? raw.actionMessage : '',
    riskStatus: typeof raw.riskStatus === 'string' ? raw.riskStatus : '',
    riskTier,
  };
}

export function isValidPublicMasterPlanResponse(
  raw: unknown
): raw is PublicMasterPlanResponse {
  if (!isPlainObject(raw)) return false;
  if ('error' in raw && raw.error) return false;
  if (!isPlainObject(raw.meta)) return false;
  if (typeof raw.meta.title !== 'string' || !raw.meta.title.trim()) return false;
  if (!Array.isArray(raw.meta.factoriesIncluded)) return false;

  const validFactories = raw.meta.factoriesIncluded.filter(isValidFactoryName);
  if (validFactories.length === 0) return false;

  if (!Array.isArray(raw.records)) return false;
  if (typeof raw.updatedAtIso !== 'string' || !raw.updatedAtIso.trim()) return false;
  if (typeof raw.referenceDateIso !== 'string' || !raw.referenceDateIso.trim()) return false;

  const resolvedFactory = isValidFactoryName(raw.selectedFactory)
    ? raw.selectedFactory
    : isValidFactoryName(raw.records[0]?.factory)
      ? (raw.records[0].factory as FactoryName)
      : null;

  if (!resolvedFactory) return false;

  for (const item of raw.records) {
    if (!isValidPublicMasterPlanRecord(item)) {
      return false;
    }
  }

  return true;
}

export function sanitizePublicMasterPlanSnapshot(
  raw: PublicMasterPlanResponse,
  nowMs = Date.now()
): CachedFactoryMasterPlanSnapshot | null {
  if (!isValidPublicMasterPlanResponse(raw)) {
    return null;
  }

  const availableFactories = raw.meta.factoriesIncluded.filter(isValidFactoryName);
  const resolvedFactory: FactoryName = isValidFactoryName(raw.selectedFactory)
    ? raw.selectedFactory
    : isValidFactoryName(raw.records[0]?.factory)
      ? raw.records[0].factory
      : availableFactories[0];

  const scopedRecords = raw.records
    .filter((rec) => rec.factory === resolvedFactory)
    .map(sanitizePublicMasterPlanRecord);

  // Never overwrite a factory cache with an anomalously empty snapshot if API passed records for another factory
  if (raw.records.length > 0 && scopedRecords.length === 0) {
    return null;
  }

  const cachedAtIso = new Date(nowMs).toISOString();

  return {
    selectedFactory: resolvedFactory,
    meta: {
      title: String(raw.meta.title),
      asOfDateRaw: typeof raw.meta.asOfDateRaw === 'string' ? raw.meta.asOfDateRaw : '',
      asOfDateIso: typeof raw.meta.asOfDateIso === 'string' ? raw.meta.asOfDateIso : '',
      factoriesIncluded: availableFactories,
      totalLines: toFiniteNumber(raw.meta.totalLines, 0),
      totalCapacityMc: toFiniteNumber(raw.meta.totalCapacityMc, 0),
    },
    records: scopedRecords,
    availableFactories,
    referenceDateIso: String(raw.referenceDateIso),
    branding: {
      companyName:
        typeof raw.branding?.companyName === 'string' && raw.branding.companyName.trim()
          ? raw.branding.companyName
          : 'Alex Apparels',
      portalTitle:
        typeof raw.branding?.portalTitle === 'string' && raw.branding.portalTitle.trim()
          ? raw.branding.portalTitle
          : 'Alpine Master Plan',
    },
    cuttingSheetSummary: isPlainObject(raw.cuttingSheetSummary)
      ? {
          hasCuttingData: Boolean(raw.cuttingSheetSummary.hasCuttingData),
          hasCuttingInputColumn: Boolean(raw.cuttingSheetSummary.hasCuttingInputColumn),
          hasOutputData: Boolean(raw.cuttingSheetSummary.hasOutputData),
          hasPackingData: Boolean(raw.cuttingSheetSummary.hasPackingData),
          lastSyncedAtIso: toNullableString(raw.cuttingSheetSummary.lastSyncedAtIso),
        }
      : undefined,
    updatedAtIso: String(raw.updatedAtIso),
    cachedAtIso,
    cachedAtMs: nowMs,
  };
}

function isValidPublicFoNeededRow(val: unknown): val is PublicFoNeededRow {
  if (!isPlainObject(val)) return false;
  if (typeof val.recordId !== 'string' || !val.recordId.trim()) return false;
  if (!isValidFactoryName(val.factory)) return false;
  if (typeof val.line !== 'string' || !val.line.trim()) return false;
  if (typeof val.style !== 'string') return false;
  if (val.status !== 'Running' && val.status !== 'Upcoming') return false;
  if (
    val.foStatus !== 'Pending' &&
    val.foStatus !== 'Under Process' &&
    val.foStatus !== 'Completed'
  ) {
    return false;
  }
  return true;
}

export function isValidPublicFoNeededResponse(
  raw: unknown
): raw is PublicFoNeededResponse {
  if (!isPlainObject(raw)) return false;
  if ('error' in raw && raw.error) return false;
  if (!isPlainObject(raw.meta)) return false;
  if (typeof raw.meta.title !== 'string') return false;
  if (!Array.isArray(raw.meta.factoriesIncluded)) return false;
  if (!Array.isArray(raw.rows)) return false;
  if (typeof raw.updatedAtIso !== 'string' || !raw.updatedAtIso.trim()) return false;
  if (typeof raw.referenceDateIso !== 'string' || !raw.referenceDateIso.trim()) return false;

  for (const row of raw.rows) {
    if (!isValidPublicFoNeededRow(row)) return false;
  }
  return true;
}

export function sanitizePublicFoNeededResponse(
  raw: PublicFoNeededResponse
): PublicFoNeededResponse | null {
  if (!isValidPublicFoNeededResponse(raw)) return null;

  const factoriesIncluded = raw.meta.factoriesIncluded.filter(isValidFactoryName);
  const rows: PublicFoNeededRow[] = raw.rows.map((row, idx) => ({
    sl: toFiniteNumber(row.sl, idx + 1),
    recordId: String(row.recordId),
    factory: row.factory,
    line: String(row.line),
    pgNumber: typeof row.pgNumber === 'string' ? row.pgNumber : '—',
    style: String(row.style),
    issueQty: toNullableFiniteNumber(row.issueQty),
    status: row.status,
    foDateNeededIso: toNullableString(row.foDateNeededIso),
    foStatus: row.foStatus,
    isFullQtyReleased: Boolean(row.isFullQtyReleased),
    rawFoStatus:
      row.rawFoStatus === 'FO Raised' ||
      row.rawFoStatus === 'In-House' ||
      row.rawFoStatus === 'Delayed'
        ? row.rawFoStatus
        : 'Pending',
  }));

  return {
    meta: {
      title: String(raw.meta.title),
      asOfDateRaw: typeof raw.meta.asOfDateRaw === 'string' ? raw.meta.asOfDateRaw : '',
      asOfDateIso: typeof raw.meta.asOfDateIso === 'string' ? raw.meta.asOfDateIso : '',
      factoriesIncluded,
    },
    referenceDateIso: String(raw.referenceDateIso),
    updatedAtIso: String(raw.updatedAtIso),
    selectedCount: toFiniteNumber(raw.selectedCount, rows.length),
    totalIssueQty: toFiniteNumber(raw.totalIssueQty, 0),
    uniquePgIssueQty: toFiniteNumber(raw.uniquePgIssueQty, 0),
    rows,
    branding: {
      companyName:
        typeof raw.branding?.companyName === 'string' && raw.branding.companyName.trim()
          ? raw.branding.companyName
          : 'Alex Apparels',
      portalTitle:
        typeof raw.branding?.portalTitle === 'string' && raw.branding.portalTitle.trim()
          ? raw.branding.portalTitle
          : 'Alpine Master Plan',
    },
  };
}

function getIndexedDbFactory(overrideFactory?: IDBFactory | null): IDBFactory | null {
  if (overrideFactory !== undefined) return overrideFactory;
  if (typeof globalThis !== 'undefined' && 'indexedDB' in globalThis && globalThis.indexedDB) {
    return globalThis.indexedDB;
  }
  return null;
}

function openOfflineDb(overrideFactory?: IDBFactory | null): Promise<IDBDatabase | null> {
  const idb = getIndexedDbFactory(overrideFactory);
  if (!idb) return Promise.resolve(null);

  return new Promise((resolve) => {
    try {
      const request = idb.open(
        MASTER_PLAN_OFFLINE_DB_NAME,
        MASTER_PLAN_OFFLINE_DB_VERSION
      );

      request.onupgradeneeded = () => {
        const db = request.result;
        if (!db.objectStoreNames.contains(STORE_FACTORY_SNAPSHOTS)) {
          db.createObjectStore(STORE_FACTORY_SNAPSHOTS, {
            keyPath: 'selectedFactory',
          });
        }
        if (!db.objectStoreNames.contains(STORE_FO_NEEDED)) {
          db.createObjectStore(STORE_FO_NEEDED, {
            keyPath: 'id',
          });
        }
        if (!db.objectStoreNames.contains(STORE_APP_META)) {
          db.createObjectStore(STORE_APP_META, {
            keyPath: 'id',
          });
        }
      };

      request.onsuccess = () => {
        resolve(request.result);
      };

      request.onerror = () => {
        resolve(null);
      };

      request.onblocked = () => {
        resolve(null);
      };
    } catch {
      resolve(null);
    }
  });
}

function runIdbRequest<T>(req: IDBRequest<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('IndexedDB request failed'));
  });
}

function awaitTransactionComplete(tx: IDBTransaction): Promise<void> {
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error || new Error('IndexedDB transaction failed'));
    tx.onabort = () => reject(tx.error || new Error('IndexedDB transaction aborted'));
  });
}

export function formatOfflineTimestamp(isoOrMs: string | number | null | undefined): string | null {
  if (isoOrMs === null || isoOrMs === undefined || isoOrMs === '') return null;
  const dt = typeof isoOrMs === 'number' ? new Date(isoOrMs) : new Date(isoOrMs);
  if (Number.isNaN(dt.getTime())) return null;

  return dt.toLocaleString([], {
    month: 'short',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
  });
}

export async function savePublicMasterPlanSnapshot(
  rawResponse: PublicMasterPlanResponse,
  options?: { idbFactory?: IDBFactory | null; nowMs?: number }
): Promise<CachedFactoryMasterPlanSnapshot | null> {
  const snapshot = sanitizePublicMasterPlanSnapshot(rawResponse, options?.nowMs);
  if (!snapshot) return null;

  const db = await openOfflineDb(options?.idbFactory);
  if (!db) return snapshot;

  try {
    const tx = db.transaction(
      [STORE_FACTORY_SNAPSHOTS, STORE_APP_META],
      'readwrite'
    );
    const snapshotStore = tx.objectStore(STORE_FACTORY_SNAPSHOTS);
    const metaStore = tx.objectStore(STORE_APP_META);

    snapshotStore.put(snapshot);
    const nextMeta: MasterPlanOfflineMetaRecord = {
      id: APP_META_KEY,
      lastSelectedFactory: snapshot.selectedFactory,
      availableFactories: snapshot.availableFactories,
      latestUpdatedAtIso: snapshot.updatedAtIso,
      lastCachedAtIso: snapshot.cachedAtIso,
      lastCachedAtMs: snapshot.cachedAtMs,
    };
    metaStore.put(nextMeta);

    await awaitTransactionComplete(tx);
    return snapshot;
  } catch {
    return null;
  } finally {
    db.close();
  }
}

export async function getPublicMasterPlanSnapshot(
  factory: FactoryName,
  options?: { idbFactory?: IDBFactory | null }
): Promise<CachedFactoryMasterPlanSnapshot | null> {
  if (!isValidFactoryName(factory)) return null;
  const db = await openOfflineDb(options?.idbFactory);
  if (!db) return null;

  try {
    const tx = db.transaction([STORE_FACTORY_SNAPSHOTS], 'readonly');
    const store = tx.objectStore(STORE_FACTORY_SNAPSHOTS);
    const result = await runIdbRequest<unknown>(store.get(factory));
    if (!isPlainObject(result)) return null;
    if (!isValidPublicMasterPlanResponse(result)) return null;
    const cachedAtIso =
      typeof result.cachedAtIso === 'string'
        ? result.cachedAtIso
        : new Date().toISOString();
    const cachedAtMs =
      typeof result.cachedAtMs === 'number' && Number.isFinite(result.cachedAtMs)
        ? result.cachedAtMs
        : Date.parse(cachedAtIso) || Date.now();
    const sanitized = sanitizePublicMasterPlanSnapshot(
      result as unknown as PublicMasterPlanResponse,
      cachedAtMs
    );
    if (!sanitized) return null;
    return {
      ...sanitized,
      cachedAtIso,
      cachedAtMs,
    };
  } catch {
    return null;
  } finally {
    db.close();
  }
}

export async function getAllCachedFactorySnapshots(
  options?: { idbFactory?: IDBFactory | null }
): Promise<CachedFactoryMasterPlanSnapshot[]> {
  const db = await openOfflineDb(options?.idbFactory);
  if (!db) return [];

  try {
    const tx = db.transaction([STORE_FACTORY_SNAPSHOTS], 'readonly');
    const store = tx.objectStore(STORE_FACTORY_SNAPSHOTS);
    const items = await runIdbRequest<unknown[]>(store.getAll());
    if (!Array.isArray(items)) return [];

    const valid: CachedFactoryMasterPlanSnapshot[] = [];
    for (const item of items) {
      if (!isPlainObject(item) || !isValidPublicMasterPlanResponse(item)) continue;
      const cachedAtIso =
        typeof item.cachedAtIso === 'string'
          ? item.cachedAtIso
          : new Date().toISOString();
      const cachedAtMs =
        typeof item.cachedAtMs === 'number' && Number.isFinite(item.cachedAtMs)
          ? item.cachedAtMs
          : Date.parse(cachedAtIso) || Date.now();
      const sanitized = sanitizePublicMasterPlanSnapshot(
        item as unknown as PublicMasterPlanResponse,
        cachedAtMs
      );
      if (sanitized) {
        valid.push({
          ...sanitized,
          cachedAtIso,
          cachedAtMs,
        });
      }
    }

    valid.sort((a, b) => b.cachedAtMs - a.cachedAtMs);
    return valid;
  } catch {
    return [];
  } finally {
    db.close();
  }
}

export async function getLatestPublicMasterPlanSnapshot(
  preferredFactory?: string | null,
  options?: { idbFactory?: IDBFactory | null }
): Promise<{
  snapshot: CachedFactoryMasterPlanSnapshot | null;
  cachedFactories: FactoryName[];
  metaState: MasterPlanOfflineMetaRecord | null;
}> {
  const db = await openOfflineDb(options?.idbFactory);
  if (!db) {
    return { snapshot: null, cachedFactories: [], metaState: null };
  }

  try {
    const tx = db.transaction([STORE_FACTORY_SNAPSHOTS, STORE_APP_META], 'readonly');
    const snapshotStore = tx.objectStore(STORE_FACTORY_SNAPSHOTS);
    const metaStore = tx.objectStore(STORE_APP_META);

    const [rawSnapshots, rawMeta] = await Promise.all([
      runIdbRequest<unknown[]>(snapshotStore.getAll()),
      runIdbRequest<unknown>(metaStore.get(APP_META_KEY)),
    ]);

    const validSnapshots: CachedFactoryMasterPlanSnapshot[] = [];
    if (Array.isArray(rawSnapshots)) {
      for (const item of rawSnapshots) {
        if (!isPlainObject(item) || !isValidPublicMasterPlanResponse(item)) continue;
        const cachedAtIso =
          typeof item.cachedAtIso === 'string'
            ? item.cachedAtIso
            : new Date().toISOString();
        const cachedAtMs =
          typeof item.cachedAtMs === 'number' && Number.isFinite(item.cachedAtMs)
            ? item.cachedAtMs
            : Date.parse(cachedAtIso) || Date.now();
        const sanitized = sanitizePublicMasterPlanSnapshot(
          item as unknown as PublicMasterPlanResponse,
          cachedAtMs
        );
        if (sanitized) {
          validSnapshots.push({
            ...sanitized,
            cachedAtIso,
            cachedAtMs,
          });
        }
      }
    }

    const metaState: MasterPlanOfflineMetaRecord | null = isPlainObject(rawMeta)
      ? {
          id: APP_META_KEY,
          lastSelectedFactory: isValidFactoryName(rawMeta.lastSelectedFactory)
            ? rawMeta.lastSelectedFactory
            : null,
          availableFactories: Array.isArray(rawMeta.availableFactories)
            ? rawMeta.availableFactories.filter(isValidFactoryName)
            : [],
          latestUpdatedAtIso: toNullableString(rawMeta.latestUpdatedAtIso),
          lastCachedAtIso: toNullableString(rawMeta.lastCachedAtIso),
          lastCachedAtMs: toNullableFiniteNumber(rawMeta.lastCachedAtMs),
        }
      : null;

    const cachedFactories = validSnapshots.map((s) => s.selectedFactory);

    let chosen: CachedFactoryMasterPlanSnapshot | null = null;
    if (preferredFactory && isValidFactoryName(preferredFactory)) {
      chosen =
        validSnapshots.find((s) => s.selectedFactory === preferredFactory) ?? null;
    }
    if (!chosen && metaState?.lastSelectedFactory) {
      chosen =
        validSnapshots.find(
          (s) => s.selectedFactory === metaState.lastSelectedFactory
        ) ?? null;
    }
    if (!chosen && validSnapshots.length > 0) {
      chosen = [...validSnapshots].sort((a, b) => b.cachedAtMs - a.cachedAtMs)[0];
    }

    return {
      snapshot: chosen,
      cachedFactories,
      metaState,
    };
  } catch {
    return { snapshot: null, cachedFactories: [], metaState: null };
  } finally {
    db.close();
  }
}

export async function savePublicFoNeededSnapshot(
  rawResponse: PublicFoNeededResponse,
  options?: { idbFactory?: IDBFactory | null; nowMs?: number }
): Promise<CachedPublicFoNeededSnapshot | null> {
  const sanitized = sanitizePublicFoNeededResponse(rawResponse);
  if (!sanitized) return null;

  const nowMs = options?.nowMs ?? Date.now();
  const record: CachedPublicFoNeededSnapshot = {
    id: FO_NEEDED_KEY,
    data: sanitized,
    updatedAtIso: sanitized.updatedAtIso,
    cachedAtIso: new Date(nowMs).toISOString(),
    cachedAtMs: nowMs,
  };

  const db = await openOfflineDb(options?.idbFactory);
  if (!db) return record;

  try {
    const tx = db.transaction([STORE_FO_NEEDED], 'readwrite');
    const store = tx.objectStore(STORE_FO_NEEDED);
    store.put(record);
    await awaitTransactionComplete(tx);
    return record;
  } catch {
    return null;
  } finally {
    db.close();
  }
}

export async function getPublicFoNeededSnapshot(
  options?: { idbFactory?: IDBFactory | null }
): Promise<CachedPublicFoNeededSnapshot | null> {
  const db = await openOfflineDb(options?.idbFactory);
  if (!db) return null;

  try {
    const tx = db.transaction([STORE_FO_NEEDED], 'readonly');
    const store = tx.objectStore(STORE_FO_NEEDED);
    const raw = await runIdbRequest<unknown>(store.get(FO_NEEDED_KEY));
    if (!isPlainObject(raw) || !isPlainObject(raw.data)) return null;

    const sanitized = sanitizePublicFoNeededResponse(
      raw.data as unknown as PublicFoNeededResponse
    );
    if (!sanitized) return null;

    const cachedAtIso =
      typeof raw.cachedAtIso === 'string'
        ? raw.cachedAtIso
        : new Date().toISOString();
    const cachedAtMs =
      typeof raw.cachedAtMs === 'number' && Number.isFinite(raw.cachedAtMs)
        ? raw.cachedAtMs
        : Date.parse(cachedAtIso) || Date.now();

    return {
      id: FO_NEEDED_KEY,
      data: sanitized,
      updatedAtIso: sanitized.updatedAtIso,
      cachedAtIso,
      cachedAtMs,
    };
  } catch {
    return null;
  } finally {
    db.close();
  }
}

export async function clearPublicMasterPlanOfflineStore(
  options?: { idbFactory?: IDBFactory | null }
): Promise<void> {
  const db = await openOfflineDb(options?.idbFactory);
  if (!db) return;

  try {
    const tx = db.transaction(
      [STORE_FACTORY_SNAPSHOTS, STORE_FO_NEEDED, STORE_APP_META],
      'readwrite'
    );
    tx.objectStore(STORE_FACTORY_SNAPSHOTS).clear();
    tx.objectStore(STORE_FO_NEEDED).clear();
    tx.objectStore(STORE_APP_META).clear();
    await awaitTransactionComplete(tx);
  } catch {
    // Ignore storage clear errors
  } finally {
    db.close();
  }
}

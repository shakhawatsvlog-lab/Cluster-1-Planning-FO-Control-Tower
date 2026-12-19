import crypto from 'crypto';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import {
  computeFoFollowupSummaryStats,
  sanitizeFoFollowupCreateInput,
  sanitizeFoFollowupUpdateInput,
  type FoFollowupCategory,
  type FoFollowupRecord,
  type FoFollowupSummaryStats,
  type FoFollowupTransferResult,
  type SanitizedFoFollowupCreate,
} from '../shared/foFollowupTypes.ts';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const DATA_DIR = path.resolve(__dirname, '../../data');
const FOLLOWUP_FILE = path.join(DATA_DIR, 'fo-followup.json');

function ensureDataDir(): void {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
}

function readAllRecords(): FoFollowupRecord[] {
  ensureDataDir();
  if (!fs.existsSync(FOLLOWUP_FILE)) {
    return [];
  }
  try {
    const raw = fs.readFileSync(FOLLOWUP_FILE, 'utf8');
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed as FoFollowupRecord[];
  } catch (err) {
    console.error('Failed to read fo-followup.json:', err);
    return [];
  }
}

function writeAllRecords(items: FoFollowupRecord[]): void {
  ensureDataDir();
  const tmpPath = `${FOLLOWUP_FILE}.${process.pid}.${Date.now()}.tmp`;
  fs.writeFileSync(tmpPath, JSON.stringify(items, null, 2), 'utf8');
  fs.renameSync(tmpPath, FOLLOWUP_FILE);
}

function sortRecordsDesc(items: FoFollowupRecord[]): FoFollowupRecord[] {
  return [...items].sort((a, b) => {
    const ua = a.updatedAtIso || a.addedAtIso || '';
    const ub = b.updatedAtIso || b.addedAtIso || '';
    if (ua !== ub) return ub.localeCompare(ua);
    return b.id.localeCompare(a.id);
  });
}

function makeRecordFromSanitized(
  input: SanitizedFoFollowupCreate,
  nowIso: string
): FoFollowupRecord {
  return {
    id: `fof_${crypto.randomBytes(10).toString('hex')}`,
    sourceKey: input.sourceKey,
    sourceRecordId: input.sourceRecordId,
    factory: input.factory,
    line: input.line,
    pgNumber: input.pgNumber,
    style: input.style,
    issueQty: input.issueQty,
    orderStage: input.orderStage,
    foDateNeededIso: input.foDateNeededIso,
    category: input.category,
    materialStatus: input.materialStatus,
    materialReceivedDate: input.materialReceivedDate,
    materialRemarks: input.materialRemarks,
    foReleaseStatus: input.foReleaseStatus,
    foReleaseDate: input.foReleaseDate,
    merchandiserRemarks: input.merchandiserRemarks,
    generalRemarks: input.generalRemarks,
    addedAtIso: nowIso,
    updatedAtIso: nowIso,
  };
}

export function listFoFollowupRecords(): {
  items: FoFollowupRecord[];
  summary: FoFollowupSummaryStats;
} {
  const sorted = sortRecordsDesc(readAllRecords());
  return {
    items: sorted,
    summary: computeFoFollowupSummaryStats(sorted),
  };
}

export function createFoFollowupRecord(
  raw: unknown
):
  | { ok: true; item: FoFollowupRecord; status: 201 }
  | { ok: false; error: string; status: 400 | 409 } {
  const parsed = sanitizeFoFollowupCreateInput(raw);
  if (!parsed.ok) {
    return { ok: false, error: parsed.error, status: 400 };
  }

  const existing = readAllRecords();
  if (existing.some((r) => r.sourceKey === parsed.value.sourceKey)) {
    return {
      ok: false,
      error: `PG ${parsed.value.pgNumber} (${parsed.value.factory}) is already in FO Followup.`,
      status: 409,
    };
  }

  const nowIso = new Date().toISOString();
  const created = makeRecordFromSanitized(parsed.value, nowIso);
  writeAllRecords([created, ...existing]);
  return { ok: true, item: created, status: 201 };
}

export function transferFoFollowupRecords(
  rawItems: unknown,
  defaultCategory: FoFollowupCategory = 'Production Trims / Accessories'
):
  | { ok: true; result: FoFollowupTransferResult }
  | { ok: false; error: string; status: 400 } {
  if (!Array.isArray(rawItems) || rawItems.length === 0) {
    return { ok: false, error: 'Please select at least one item to add to FO Followup.', status: 400 };
  }
  if (rawItems.length > 200) {
    return { ok: false, error: 'Maximum 200 items can be transferred at once.', status: 400 };
  }

  const sanitizedList: SanitizedFoFollowupCreate[] = [];
  for (let i = 0; i < rawItems.length; i += 1) {
    const res = sanitizeFoFollowupCreateInput(rawItems[i], defaultCategory);
    if (!res.ok) {
      return { ok: false, error: `Item ${i + 1}: ${res.error}`, status: 400 };
    }
    sanitizedList.push(res.value);
  }

  const existing = readAllRecords();
  const seenKeys = new Set(existing.map((r) => r.sourceKey));
  const nowIso = new Date().toISOString();
  const addedItems: FoFollowupRecord[] = [];
  const skippedSourceKeys: string[] = [];

  for (const input of sanitizedList) {
    if (seenKeys.has(input.sourceKey)) {
      skippedSourceKeys.push(input.sourceKey);
      continue;
    }
    seenKeys.add(input.sourceKey);
    addedItems.push(makeRecordFromSanitized(input, nowIso));
  }

  if (addedItems.length > 0) {
    writeAllRecords([...addedItems, ...existing]);
  }

  const addedCount = addedItems.length;
  const skippedDuplicateCount = skippedSourceKeys.length;
  const parts: string[] = [];
  if (addedCount > 0) {
    parts.push(`${addedCount} item${addedCount === 1 ? '' : 's'} added to FO Followup`);
  }
  if (skippedDuplicateCount > 0) {
    parts.push(
      `${skippedDuplicateCount} duplicate${skippedDuplicateCount === 1 ? '' : 's'} skipped`
    );
  }
  const message = parts.length > 0 ? `${parts.join(', ')}.` : 'No items were added.';

  return {
    ok: true,
    result: {
      ok: true,
      addedCount,
      skippedDuplicateCount,
      addedItems,
      skippedSourceKeys,
      message,
    },
  };
}

export function updateFoFollowupRecord(
  id: string,
  rawPatch: unknown
):
  | { ok: true; item: FoFollowupRecord }
  | { ok: false; error: string; status: 400 | 404 } {
  const cleanId = id.trim();
  if (!cleanId) {
    return { ok: false, error: 'Missing followup record ID.', status: 400 };
  }
  const parsed = sanitizeFoFollowupUpdateInput(rawPatch);
  if (!parsed.ok) {
    return { ok: false, error: parsed.error, status: 400 };
  }

  const existing = readAllRecords();
  const idx = existing.findIndex((r) => r.id === cleanId);
  if (idx === -1) {
    return { ok: false, error: 'FO Followup record not found.', status: 404 };
  }

  const current = existing[idx];
  const updated: FoFollowupRecord = {
    ...current,
    ...parsed.value,
    updatedAtIso: new Date().toISOString(),
  };

  existing[idx] = updated;
  writeAllRecords(existing);
  return { ok: true, item: updated };
}

export function deleteFoFollowupRecord(
  id: string
): { ok: true; deletedId: string } | { ok: false; error: string; status: 400 | 404 } {
  const cleanId = id.trim();
  if (!cleanId) {
    return { ok: false, error: 'Missing followup record ID.', status: 400 };
  }

  const existing = readAllRecords();
  const next = existing.filter((r) => r.id !== cleanId);
  if (next.length === existing.length) {
    return { ok: false, error: 'FO Followup record not found.', status: 404 };
  }

  writeAllRecords(next);
  return { ok: true, deletedId: cleanId };
}

import { ALLOWED_FACTORIES, type FactoryName } from './plannerTypes.ts';

export const FO_FOLLOWUP_CATEGORIES = [
  'Production Trims / Accessories',
  'Packing Trims',
] as const;

export type FoFollowupCategory = (typeof FO_FOLLOWUP_CATEGORIES)[number];

export const FO_FOLLOWUP_MATERIAL_STATUSES = [
  'Not Received',
  'Partially Received',
  'Fully Received',
] as const;

export type FoFollowupMaterialStatus = (typeof FO_FOLLOWUP_MATERIAL_STATUSES)[number];

export const FO_FOLLOWUP_RELEASE_STATUSES = [
  'Not Released',
  'Partially Released',
  'Fully Released',
] as const;

export type FoFollowupReleaseStatus = (typeof FO_FOLLOWUP_RELEASE_STATUSES)[number];

export const FO_FOLLOWUP_ORDER_STAGES = ['Running', 'Upcoming'] as const;

export type FoFollowupOrderStage = (typeof FO_FOLLOWUP_ORDER_STAGES)[number];

export interface FoFollowupRecord {
  id: string;
  sourceKey: string;
  sourceRecordId: string | null;
  factory: FactoryName;
  line: string;
  pgNumber: string;
  style: string;
  issueQty: number | null;
  orderStage: FoFollowupOrderStage;
  foDateNeededIso: string | null;
  category: FoFollowupCategory;
  materialStatus: FoFollowupMaterialStatus;
  materialReceivedDate: string | null;
  materialRemarks: string;
  foReleaseStatus: FoFollowupReleaseStatus;
  foReleaseDate: string | null;
  merchandiserRemarks: string;
  generalRemarks: string;
  addedAtIso: string;
  updatedAtIso: string;
}

export interface FoFollowupCreateInput {
  sourceRecordId?: string | null;
  factory: FactoryName;
  line: string;
  pgNumber: string;
  style: string;
  issueQty?: number | null;
  orderStage?: FoFollowupOrderStage;
  foDateNeededIso?: string | null;
  category?: FoFollowupCategory;
  materialStatus?: FoFollowupMaterialStatus;
  materialReceivedDate?: string | null;
  materialRemarks?: string;
  foReleaseStatus?: FoFollowupReleaseStatus;
  foReleaseDate?: string | null;
  merchandiserRemarks?: string;
  generalRemarks?: string;
}

export interface FoFollowupUpdateInput {
  category?: FoFollowupCategory;
  materialStatus?: FoFollowupMaterialStatus;
  materialReceivedDate?: string | null;
  materialRemarks?: string;
  foReleaseStatus?: FoFollowupReleaseStatus;
  foReleaseDate?: string | null;
  merchandiserRemarks?: string;
  generalRemarks?: string;
}

export interface FoFollowupTransferResult {
  ok: boolean;
  addedCount: number;
  skippedDuplicateCount: number;
  addedItems: FoFollowupRecord[];
  skippedSourceKeys: string[];
  message: string;
}

export interface FoFollowupSummaryStats {
  total: number;
  productionTrims: number;
  packingTrims: number;
  materialsNotReceived: number;
  materialsPartiallyReceived: number;
  materialsFullyReceived: number;
  foNotReleased: number;
  foPartiallyReleased: number;
  foFullyReleased: number;
  fullyCompleted: number;
}

const ISO_DATE_RE = /^\d{4}-\d{2}-\d{2}$/;

function isValidIsoDate(val: string): boolean {
  if (!ISO_DATE_RE.test(val)) return false;
  const parsed = new Date(`${val}T00:00:00Z`);
  return !Number.isNaN(parsed.getTime()) && parsed.toISOString().slice(0, 10) === val;
}

function cleanText(raw: unknown, maxLen: number): string {
  if (typeof raw !== 'string') return '';
  return raw.replace(/\r\n/g, '\n').trim().slice(0, maxLen);
}

function cleanOptionalDate(raw: unknown): { valid: boolean; value: string | null } {
  if (raw === null || raw === undefined || raw === '') {
    return { valid: true, value: null };
  }
  if (typeof raw !== 'string') {
    return { valid: false, value: null };
  }
  const trimmed = raw.trim();
  if (!trimmed) {
    return { valid: true, value: null };
  }
  const isoCandidate = trimmed.slice(0, 10);
  if (!isValidIsoDate(isoCandidate)) {
    return { valid: false, value: null };
  }
  return { valid: true, value: isoCandidate };
}

function cleanIssueQty(raw: unknown): { valid: boolean; value: number | null } {
  if (raw === null || raw === undefined || raw === '') {
    return { valid: true, value: null };
  }
  const num = typeof raw === 'number' ? raw : Number(String(raw).replace(/,/g, '').trim());
  if (!Number.isFinite(num) || num < 0 || num > 100_000_000) {
    return { valid: false, value: null };
  }
  return { valid: true, value: Math.round(num) };
}

function normalizeFactory(raw: unknown): FactoryName | null {
  if (typeof raw !== 'string') return null;
  const upper = raw.trim().toUpperCase().replace(/\s+/g, ' ');
  return ALLOWED_FACTORIES.includes(upper as FactoryName) ? (upper as FactoryName) : null;
}

export function isFoFollowupCategory(val: unknown): val is FoFollowupCategory {
  return (
    typeof val === 'string' &&
    (FO_FOLLOWUP_CATEGORIES as readonly string[]).includes(val)
  );
}

export function isFoFollowupMaterialStatus(val: unknown): val is FoFollowupMaterialStatus {
  return (
    typeof val === 'string' &&
    (FO_FOLLOWUP_MATERIAL_STATUSES as readonly string[]).includes(val)
  );
}

export function isFoFollowupReleaseStatus(val: unknown): val is FoFollowupReleaseStatus {
  return (
    typeof val === 'string' &&
    (FO_FOLLOWUP_RELEASE_STATUSES as readonly string[]).includes(val)
  );
}

export function isFoFollowupOrderStage(val: unknown): val is FoFollowupOrderStage {
  return (
    typeof val === 'string' &&
    (FO_FOLLOWUP_ORDER_STAGES as readonly string[]).includes(val)
  );
}

export function buildFoFollowupSourceKey(input: {
  sourceRecordId?: string | null;
  factory: string;
  line: string;
  pgNumber: string;
  style: string;
}): string {
  const rid = typeof input.sourceRecordId === 'string' ? input.sourceRecordId.trim() : '';
  if (rid) {
    return `rec:${rid.toLowerCase().slice(0, 120)}`;
  }
  const fac = input.factory.trim().toUpperCase().replace(/\s+/g, ' ');
  const line = input.line.trim().toUpperCase().replace(/\s+/g, ' ');
  const pg = input.pgNumber.trim().toUpperCase().replace(/\s+/g, ' ');
  const style = input.style.trim().toUpperCase().replace(/\s+/g, ' ');
  return `comp:${fac}|${line}|${pg}|${style}`.slice(0, 240);
}

export interface SanitizedFoFollowupCreate {
  sourceKey: string;
  sourceRecordId: string | null;
  factory: FactoryName;
  line: string;
  pgNumber: string;
  style: string;
  issueQty: number | null;
  orderStage: FoFollowupOrderStage;
  foDateNeededIso: string | null;
  category: FoFollowupCategory;
  materialStatus: FoFollowupMaterialStatus;
  materialReceivedDate: string | null;
  materialRemarks: string;
  foReleaseStatus: FoFollowupReleaseStatus;
  foReleaseDate: string | null;
  merchandiserRemarks: string;
  generalRemarks: string;
}

export function sanitizeFoFollowupCreateInput(
  raw: unknown,
  defaultCategory: FoFollowupCategory = 'Production Trims / Accessories'
):
  | { ok: true; value: SanitizedFoFollowupCreate }
  | { ok: false; error: string } {
  if (!raw || typeof raw !== 'object') {
    return { ok: false, error: 'Invalid followup item payload.' };
  }
  const obj = raw as Record<string, unknown>;

  const factory = normalizeFactory(obj.factory);
  if (!factory) {
    return { ok: false, error: 'Factory must be one of ALEX 1, ALEX 3, ALEX 5, or ALEX 12.' };
  }

  const line = cleanText(obj.line, 80);
  const pgNumber = cleanText(obj.pgNumber, 80) || '—';
  const style = cleanText(obj.style, 240);
  if (!style) {
    return { ok: false, error: 'Style / Description is required.' };
  }

  const sourceRecordIdRaw = cleanText(obj.sourceRecordId, 120);
  const sourceRecordId = sourceRecordIdRaw ? sourceRecordIdRaw : null;

  const qtyRes = cleanIssueQty(obj.issueQty);
  if (!qtyRes.valid) {
    return { ok: false, error: 'Issue Qty must be a non-negative number.' };
  }

  const orderStage: FoFollowupOrderStage = isFoFollowupOrderStage(obj.orderStage)
    ? obj.orderStage
    : 'Upcoming';

  const foDateRes = cleanOptionalDate(obj.foDateNeededIso);
  if (!foDateRes.valid) {
    return { ok: false, error: 'FO Date Needed must be a valid YYYY-MM-DD date.' };
  }

  const category: FoFollowupCategory = isFoFollowupCategory(obj.category)
    ? obj.category
    : defaultCategory;

  const materialStatus: FoFollowupMaterialStatus = isFoFollowupMaterialStatus(obj.materialStatus)
    ? obj.materialStatus
    : 'Not Received';

  const matDateRes = cleanOptionalDate(obj.materialReceivedDate);
  if (!matDateRes.valid) {
    return { ok: false, error: 'Material received date must be a valid YYYY-MM-DD date.' };
  }

  const foReleaseStatus: FoFollowupReleaseStatus = isFoFollowupReleaseStatus(obj.foReleaseStatus)
    ? obj.foReleaseStatus
    : 'Not Released';

  const relDateRes = cleanOptionalDate(obj.foReleaseDate);
  if (!relDateRes.valid) {
    return { ok: false, error: 'FO release date must be a valid YYYY-MM-DD date.' };
  }

  const sourceKey = buildFoFollowupSourceKey({
    sourceRecordId,
    factory,
    line,
    pgNumber,
    style,
  });

  return {
    ok: true,
    value: {
      sourceKey,
      sourceRecordId,
      factory,
      line,
      pgNumber,
      style,
      issueQty: qtyRes.value,
      orderStage,
      foDateNeededIso: foDateRes.value,
      category,
      materialStatus,
      materialReceivedDate: matDateRes.value,
      materialRemarks: cleanText(obj.materialRemarks, 500),
      foReleaseStatus,
      foReleaseDate: relDateRes.value,
      merchandiserRemarks: cleanText(obj.merchandiserRemarks, 500),
      generalRemarks: cleanText(obj.generalRemarks, 500),
    },
  };
}

export function sanitizeFoFollowupUpdateInput(
  raw: unknown
):
  | { ok: true; value: FoFollowupUpdateInput }
  | { ok: false; error: string } {
  if (!raw || typeof raw !== 'object') {
    return { ok: false, error: 'Invalid followup update payload.' };
  }
  const obj = raw as Record<string, unknown>;
  const patch: FoFollowupUpdateInput = {};

  if ('category' in obj) {
    if (!isFoFollowupCategory(obj.category)) {
      return { ok: false, error: 'Invalid followup category.' };
    }
    patch.category = obj.category;
  }

  if ('materialStatus' in obj) {
    if (!isFoFollowupMaterialStatus(obj.materialStatus)) {
      return { ok: false, error: 'Invalid material receiving status.' };
    }
    patch.materialStatus = obj.materialStatus;
  }

  if ('materialReceivedDate' in obj) {
    const res = cleanOptionalDate(obj.materialReceivedDate);
    if (!res.valid) {
      return { ok: false, error: 'Material received date must be a valid YYYY-MM-DD date.' };
    }
    patch.materialReceivedDate = res.value;
  }

  if ('materialRemarks' in obj) {
    patch.materialRemarks = cleanText(obj.materialRemarks, 500);
  }

  if ('foReleaseStatus' in obj) {
    if (!isFoFollowupReleaseStatus(obj.foReleaseStatus)) {
      return { ok: false, error: 'Invalid merchandiser FO release status.' };
    }
    patch.foReleaseStatus = obj.foReleaseStatus;
  }

  if ('foReleaseDate' in obj) {
    const res = cleanOptionalDate(obj.foReleaseDate);
    if (!res.valid) {
      return { ok: false, error: 'FO release date must be a valid YYYY-MM-DD date.' };
    }
    patch.foReleaseDate = res.value;
  }

  if ('merchandiserRemarks' in obj) {
    patch.merchandiserRemarks = cleanText(obj.merchandiserRemarks, 500);
  }

  if ('generalRemarks' in obj) {
    patch.generalRemarks = cleanText(obj.generalRemarks, 500);
  }

  if (Object.keys(patch).length === 0) {
    return { ok: false, error: 'No valid update fields provided.' };
  }

  return { ok: true, value: patch };
}

export function isFoFollowupCompleted(item: FoFollowupRecord): boolean {
  return (
    item.materialStatus === 'Fully Received' && item.foReleaseStatus === 'Fully Released'
  );
}

export function computeFoFollowupSummaryStats(
  items: FoFollowupRecord[]
): FoFollowupSummaryStats {
  let productionTrims = 0;
  let packingTrims = 0;
  let materialsNotReceived = 0;
  let materialsPartiallyReceived = 0;
  let materialsFullyReceived = 0;
  let foNotReleased = 0;
  let foPartiallyReleased = 0;
  let foFullyReleased = 0;
  let fullyCompleted = 0;

  for (const item of items) {
    if (item.category === 'Production Trims / Accessories') {
      productionTrims += 1;
    } else if (item.category === 'Packing Trims') {
      packingTrims += 1;
    }

    if (item.materialStatus === 'Not Received') materialsNotReceived += 1;
    else if (item.materialStatus === 'Partially Received') materialsPartiallyReceived += 1;
    else if (item.materialStatus === 'Fully Received') materialsFullyReceived += 1;

    if (item.foReleaseStatus === 'Not Released') foNotReleased += 1;
    else if (item.foReleaseStatus === 'Partially Released') foPartiallyReleased += 1;
    else if (item.foReleaseStatus === 'Fully Released') foFullyReleased += 1;

    if (isFoFollowupCompleted(item)) fullyCompleted += 1;
  }

  return {
    total: items.length,
    productionTrims,
    packingTrims,
    materialsNotReceived,
    materialsPartiallyReceived,
    materialsFullyReceived,
    foNotReleased,
    foPartiallyReleased,
    foFullyReleased,
    fullyCompleted,
  };
}

export function combineFoFollowupRemarks(item: FoFollowupRecord): string {
  const parts: string[] = [];
  if (item.materialRemarks) parts.push(`Mat: ${item.materialRemarks}`);
  if (item.merchandiserRemarks) parts.push(`FO: ${item.merchandiserRemarks}`);
  if (item.generalRemarks) parts.push(item.generalRemarks);
  return parts.join(' | ');
}

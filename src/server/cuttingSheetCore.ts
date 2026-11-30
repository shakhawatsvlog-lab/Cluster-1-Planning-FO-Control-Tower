import crypto from 'node:crypto';
import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import {
  ALLOWED_FACTORIES,
  detectFullQtyReleasedFromText,
  parseCsvRows,
} from '../shared/plannerTypes.ts';
import type {
  DailyCuttingEntry,
  FactoryName,
  PlanningRecord,
} from '../shared/plannerTypes.ts';
import type {
  CuttingSheetLinkRole,
  CuttingSheetSyncConfig,
  CuttingSheetSyncLog,
  CuttingSheetSyncMode,
  FactorySyncStatusMap,
  NormalizedProductionRow,
  ProductionSyncSummary,
  SheetValidationIssue,
} from '../shared/cuttingSheetTypes.ts';
import type { PersistedWorkspaceData, RecordSheetPatch } from './workspaceLogic.ts';

export type SyncRecordCompact = Pick<
  PlanningRecord,
  'id' | 'factory' | 'line' | 'pgNumber' | 'style' | 'isManualRunning' | 'orderStatus'
>;

export const DEFAULT_MAX_UPLOAD_BYTES = 15 * 1024 * 1024;

export interface CuttingSheetSyncDeps {
  getState: () => Promise<PersistedWorkspaceData> | PersistedWorkspaceData;
  applySynced: (params: {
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
  }) => Promise<PersistedWorkspaceData> | PersistedWorkspaceData;
  assertUrlSafe: (url: string) => Promise<unknown>;
  maxUploadBytes?: number;
  preferCsv?: boolean;
}

const MONTH_MAP: Record<string, number> = {
  jan: 0,
  feb: 1,
  mar: 2,
  apr: 3,
  may: 4,
  jun: 5,
  jul: 6,
  aug: 7,
  sep: 8,
  sept: 8,
  oct: 9,
  nov: 10,
  dec: 11,
};

export function resolveSheetCsvUrl(rawUrl: string, preferCsv = false): string {
  const trimmed = rawUrl.trim();
  if (!trimmed) return '';

  // Handle Google Sheets "Publish to web" URL
  if (trimmed.includes('docs.google.com/spreadsheets/d/e/')) {
    if (trimmed.includes('output=csv')) return trimmed;
    const base = trimmed.replace(/\/pubhtml.*$/i, '/pub');
    try {
      const parsed = new URL(trimmed);
      const gid = parsed.searchParams.get('gid');
      const out = new URL(base);
      out.searchParams.set('output', 'csv');
      if (gid) out.searchParams.set('gid', gid);
      return out.toString();
    } catch {
      return base.includes('?') ? `${base}&output=csv` : `${base}?output=csv`;
    }
  }

  // Handle standard Google Sheets share/edit/view URL
  const sheetMatch = trimmed.match(/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  if (sheetMatch) {
    const spreadsheetId = sheetMatch[1];
    let gid = '';
    try {
      const u = new URL(trimmed);
      gid = u.searchParams.get('gid') || '';
      if (!gid && u.hash) {
        const hashMatch = u.hash.match(/gid=(\d+)/);
        if (hashMatch) gid = hashMatch[1];
      }
    } catch {
      const hashMatch = trimmed.match(/gid=(\d+)/);
      if (hashMatch) gid = hashMatch[1];
    }
    const exportUrl = new URL(
      `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export`
    );
    // In Cloudflare Worker (preferCsv = true), always export lightweight CSV to avoid heavy XLSX zip/XML CPU usage.
    // Otherwise: if a specific non-zero tab gid is targeted, export CSV; else export .xlsx workbook so all tabs are included.
    if (preferCsv || (gid && gid !== '0')) {
      exportUrl.searchParams.set('format', 'csv');
      if (gid) exportUrl.searchParams.set('gid', gid);
    } else {
      exportUrl.searchParams.set('format', 'xlsx');
    }
    return exportUrl.toString();
  }

  // Handle SharePoint / OneDrive for Business shared Excel URLs
  if (/sharepoint\.com/i.test(trimmed)) {
    try {
      const u = new URL(trimmed);
      if (!u.searchParams.has('download')) {
        u.searchParams.set('download', '1');
      }
      return u.toString();
    } catch {
      return trimmed.includes('?') ? `${trimmed}&download=1` : `${trimmed}?download=1`;
    }
  }

  // Handle personal OneDrive URLs
  if (/onedrive\.live\.com/i.test(trimmed)) {
    try {
      const u = new URL(trimmed);
      if (u.pathname.includes('embed')) {
        u.pathname = u.pathname.replace('embed', 'download');
      } else if (!u.searchParams.has('download')) {
        u.searchParams.set('download', '1');
      }
      return u.toString();
    } catch {
      return trimmed.includes('?') ? `${trimmed}&download=1` : `${trimmed}?download=1`;
    }
  }

  // Handle Dropbox shared link
  if (trimmed.includes('dropbox.com') && trimmed.includes('dl=0')) {
    return trimmed.replace('dl=0', 'dl=1');
  }

  return trimmed;
}

export function detectFactoryHintFromText(raw: string): FactoryName | null {
  const upper = raw.toUpperCase();
  if (/\bALEX[\s\-_]*12\b/.test(upper) || /\bA[\s\-_]*12\b/.test(upper) || /\bUNIT[\s\-_]*12\b/.test(upper)) {
    return 'ALEX 12';
  }
  if (/\bALEX[\s\-_]*5\b/.test(upper) || /\bA[\s\-_]*5\b/.test(upper) || /\bUNIT[\s\-_]*5\b/.test(upper)) {
    return 'ALEX 5';
  }
  if (/\bALEX[\s\-_]*3\b/.test(upper) || /\bA[\s\-_]*3\b/.test(upper) || /\bUNIT[\s\-_]*3\b/.test(upper)) {
    return 'ALEX 3';
  }
  if (/\bALEX[\s\-_]*1\b/.test(upper) || /\bA[\s\-_]*1\b/.test(upper) || /\bUNIT[\s\-_]*1\b/.test(upper)) {
    return 'ALEX 1';
  }
  return null;
}

function normalizeFactoryValue(raw: string): FactoryName | null {
  const compact = raw.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (!compact) return null;
  if (compact === 'ALEX12' || compact === 'A12' || compact === 'UNIT12') return 'ALEX 12';
  if (compact === 'ALEX5' || compact === 'A5' || compact === 'UNIT5') return 'ALEX 5';
  if (compact === 'ALEX3' || compact === 'A3' || compact === 'UNIT3') return 'ALEX 3';
  if (compact === 'ALEX1' || compact === 'A1' || compact === 'UNIT1') return 'ALEX 1';
  for (const fac of ALLOWED_FACTORIES) {
    if (fac.replace(/\s+/g, '') === compact) return fac;
  }
  return null;
}

function normalizePgValue(raw: string): string | null {
  const clean = raw.trim().toUpperCase();
  if (!clean) return null;
  const pgMatch = clean.match(/PG[\s#\-:]*(\d{3,8})/i);
  if (pgMatch) return `PG-${pgMatch[1]}`;
  const digitsOnly = clean.match(/^\d{4,7}$/);
  if (digitsOnly) return `PG-${digitsOnly[0]}`;
  return null;
}

function extractExtraStyleCodeTokens(raw: string): string[] {
  const upper = raw.toUpperCase();
  const tokens: string[] = [];
  const matches = upper.match(/\b(TLCS\d{3,4}[A-Z]*|CS\d{3,4}[A-Z]*|LST\d{3,4}[A-Z]*|ST\d{3,4}[A-Z]*|MM\d{3,5}|LK\d{3,4}|K\d{3,4})\b/g);
  if (matches) {
    for (const m of matches) {
      if (!tokens.includes(m)) tokens.push(m);
    }
  }
  const fiveDigits = upper.match(/\b(\d{5})\b/g);
  if (fiveDigits) {
    for (const d of fiveDigits) {
      if (!tokens.includes(d)) tokens.push(d);
    }
  }
  return tokens;
}

function extractLineTokens(raw: string): string[] {
  const cleaned = raw.trim().toUpperCase();
  if (!cleaned) return [];
  const parts = cleaned.split(/[-,/&\s]+/).filter(Boolean);
  const tokens: string[] = [];
  for (const part of parts) {
    const m = part.match(/(\d{1,3}[A-Z]?)$/);
    if (m && !tokens.includes(m[1])) {
      tokens.push(m[1]);
    }
  }
  return tokens;
}

function toIsoDate(year: number, monthIndex: number, day: number): string | null {
  if (year < 2000 || year > 2100 || monthIndex < 0 || monthIndex > 11 || day < 1 || day > 31) {
    return null;
  }
  const dt = new Date(Date.UTC(year, monthIndex, day));
  if (
    dt.getUTCFullYear() !== year ||
    dt.getUTCMonth() !== monthIndex ||
    dt.getUTCDate() !== day
  ) {
    return null;
  }
  return dt.toISOString().slice(0, 10);
}

export function parseFlexibleSheetDate(raw: string, fallbackYear: number): string | null {
  const s = raw.trim();
  if (!s) return null;

  // Excel serial date number (e.g. 45000..60000)
  if (/^\d{5}(?:\.\d+)?$/.test(s)) {
    const serial = Number(s);
    if (serial >= 30000 && serial <= 80000) {
      const utcMs = Math.round((serial - 25569) * 86400 * 1000);
      const dt = new Date(utcMs);
      const iso = toIsoDate(dt.getUTCFullYear(), dt.getUTCMonth(), dt.getUTCDate());
      if (iso) return iso;
    }
  }

  // ISO YYYY-MM-DD or YYYY/MM/DD
  const isoMatch = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (isoMatch) {
    return toIsoDate(Number(isoMatch[1]), Number(isoMatch[2]) - 1, Number(isoMatch[3]));
  }

  // JS Date.toString() like "Thu Nov 19 2026 00:00:00 GMT..."
  const jsDateMatch = s.match(/^[A-Za-z]{3}\s+([A-Za-z]{3})\s+(\d{1,2})\s+(\d{4})\b/);
  if (jsDateMatch) {
    const mon = MONTH_MAP[jsDateMatch[1].toLowerCase()];
    if (mon !== undefined) {
      return toIsoDate(Number(jsDateMatch[3]), mon, Number(jsDateMatch[2]));
    }
  }

  // DD-MMM-YY or DD-MMM-YYYY or DD MMM YYYY or DD-MMM
  const dmyText = s.match(/^(\d{1,2})[\s\-/.]([A-Za-z]{3,9})(?:[\s\-/.](\d{2,4}))?$/);
  if (dmyText) {
    const day = Number(dmyText[1]);
    const mon = MONTH_MAP[dmyText[2].toLowerCase()];
    if (mon !== undefined) {
      let yr = fallbackYear;
      if (dmyText[3]) {
        const yNum = Number(dmyText[3]);
        yr = yNum < 100 ? 2000 + yNum : yNum;
      }
      return toIsoDate(yr, mon, day);
    }
  }

  // DD/MM/YYYY or DD-MM-YYYY or MM/DD/YYYY
  const slashMatch = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})$/);
  if (slashMatch) {
    const a = Number(slashMatch[1]);
    const b = Number(slashMatch[2]);
    const yRaw = Number(slashMatch[3]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    if (a > 12) {
      return toIsoDate(year, b - 1, a);
    }
    if (b > 12) {
      return toIsoDate(year, a - 1, b);
    }
    return toIsoDate(year, b - 1, a);
  }

  return null;
}

function parseStrictNumericCell(raw: string): { value: number | null; invalid: boolean } {
  const trimmed = raw.trim();
  if (!trimmed || /^[-—–]+$/.test(trimmed)) {
    return { value: null, invalid: false };
  }
  if (/^#(value|ref|div\/0|name|n\/a|num|null)!?$/i.test(trimmed)) {
    return { value: null, invalid: true };
  }
  const cleaned = trimmed.replace(/[,\s]/g, '').replace(/(pcs|pc|yds|yd|kg)$/i, '');
  if (!cleaned) {
    return { value: null, invalid: false };
  }
  const num = Number(cleaned);
  if (!Number.isFinite(num) || num < 0) {
    return { value: null, invalid: true };
  }
  return { value: Math.round(num), invalid: false };
}

function parseNumericCell(raw: string): number | null {
  const res = parseStrictNumericCell(raw);
  if (res.value === null || res.value <= 0) return null;
  return res.value;
}

function normalizeIdentifierString(raw: string): string {
  return raw.trim().toUpperCase().replace(/\s+/g, ' ');
}

function buildProductionRowKey(
  dateIso: string,
  line: string,
  style: string,
  po: string
): string {
  return `${dateIso}_${line}_${style}_${po}`;
}

function fastFnvHash24(input: string): string {
  let h1 = 0x811c9dc5;
  let h2 = 0x9e3779b9;
  let h3 = 0x85ebca6b;
  for (let i = 0; i < input.length; i++) {
    const c = input.charCodeAt(i);
    h1 ^= c;
    h1 = Math.imul(h1, 0x01000193);
    h2 ^= c + (i & 0xff);
    h2 = Math.imul(h2, 0x01000193);
    h3 ^= c ^ (i >>> 2);
    h3 = Math.imul(h3, 0x01000193);
  }
  return (
    (h1 >>> 0).toString(16).padStart(8, '0') +
    (h2 >>> 0).toString(16).padStart(8, '0') +
    (h3 >>> 0).toString(16).padStart(8, '0')
  );
}

export function fastBufferHashHex(
  prefix: string,
  parts: Array<{ tag: string; buffer: Uint8Array }>
): string {
  let h1 = 0x811c9dc5;
  let h2 = 0x9e3779b9;
  const mixStr = (s: string) => {
    for (let i = 0; i < s.length; i++) {
      const c = s.charCodeAt(i);
      h1 ^= c;
      h1 = Math.imul(h1, 0x01000193);
      h2 ^= c + i;
      h2 = Math.imul(h2, 0x85ebca6b);
    }
  };
  mixStr(prefix);
  for (const part of parts) {
    mixStr(part.tag);
    const buf = part.buffer;
    for (let i = 0; i < buf.length; i++) {
      const b = buf[i];
      h1 ^= b;
      h1 = Math.imul(h1, 0x01000193);
      h2 ^= b ^ (i & 0xff);
      h2 = Math.imul(h2, 0x85ebca6b);
    }
  }
  return (h1 >>> 0).toString(16).padStart(8, '0') + (h2 >>> 0).toString(16).padStart(8, '0');
}

function computeProductionRowHash(row: {
  key: string;
  dateIso: string;
  factory: FactoryName | '';
  line: string;
  style: string;
  po: string;
  pgNumber: string;
  cuttingQty: number | null;
  outputQty: number | null;
  packingQty: number | null;
}): string {
  const canonical = `${row.key}|${row.dateIso}|${row.factory}|${row.line}|${row.style}|${row.po}|${row.pgNumber}|${row.cuttingQty ?? ''}|${row.outputQty ?? ''}|${row.packingQty ?? ''}`;
  return fastFnvHash24(canonical);
}

export function mergeProductionRowsList(
  rowsList: NormalizedProductionRow[],
  preferAdditiveWithinRole = false
): NormalizedProductionRow[] {
  const byKey = new Map<string, NormalizedProductionRow>();
  for (const item of rowsList) {
    const existing = byKey.get(item.key);
    if (!existing) {
      byKey.set(item.key, { ...item });
      continue;
    }
    const nextCutting =
      item.cuttingQty !== null
        ? existing.cuttingQty !== null
          ? preferAdditiveWithinRole
            ? existing.cuttingQty + item.cuttingQty
            : Math.max(existing.cuttingQty, item.cuttingQty)
          : item.cuttingQty
        : existing.cuttingQty;
    const nextOutput =
      item.outputQty !== null
        ? existing.outputQty !== null
          ? preferAdditiveWithinRole
            ? existing.outputQty + item.outputQty
            : Math.max(existing.outputQty, item.outputQty)
          : item.outputQty
        : existing.outputQty;
    const nextPacking =
      item.packingQty !== null
        ? existing.packingQty !== null
          ? preferAdditiveWithinRole
            ? existing.packingQty + item.packingQty
            : Math.max(existing.packingQty, item.packingQty)
          : item.packingQty
        : existing.packingQty;

    const merged: NormalizedProductionRow = {
      key: existing.key,
      dateIso: existing.dateIso,
      factory: existing.factory || item.factory,
      line: existing.line || item.line,
      style: existing.style || item.style,
      po: existing.po || item.po,
      pgNumber: existing.pgNumber || item.pgNumber,
      cuttingQty: nextCutting,
      outputQty: nextOutput,
      packingQty: nextPacking,
      rowHash: '',
      updatedAtIso: item.updatedAtIso || existing.updatedAtIso,
    };
    merged.rowHash = computeProductionRowHash(merged);
    byKey.set(item.key, merged);
  }
  return Array.from(byKey.values());
}

function isSummaryOrArtifactText(raw: string): boolean {
  const norm = normalizeHeader(raw);
  if (!norm) return false;
  if (/\bpg\b|\bpg#/.test(norm)) return false;
  return /^(sub\s*total|subtotal|grand\s*total|total|ttl|po\s*data\s*ttl|daywise\s*date|summary|month\s*total|factory\s*total|floor\s*total|line\s*total|section\s*total|overall\s*total)$/.test(
    norm
  ) || /^(sub\s*total|subtotal|grand\s*total|ttl\s+of|total\s+of)\b/.test(norm);
}

function isIgnorableSummaryOrHeaderRow(row: string[], normHeaders: string[]): boolean {
  if (!row || row.every((c) => !c.trim())) return true;

  const nonEmptyIndexes: number[] = [];
  for (let i = 0; i < row.length; i++) {
    if ((row[i] || '').trim()) nonEmptyIndexes.push(i);
  }
  if (nonEmptyIndexes.length === 0) return true;

  // Check subtotal / total rows in first columns or text cells
  for (const idx of nonEmptyIndexes.slice(0, 5)) {
    if (isSummaryOrArtifactText(row[idx])) return true;
  }

  // Repeated header row artifact
  let matchedHeaderCells = 0;
  for (let i = 0; i < Math.min(row.length, normHeaders.length); i++) {
    const nh = normHeaders[i];
    if (!nh) continue;
    if (normalizeHeader(row[i] || '') === nh) {
      matchedHeaderCells += 1;
    }
  }
  if (matchedHeaderCells >= 3) return true;

  // Merged section banner artifact (only 1 non-empty non-numeric text cell, no PG/digits)
  if (nonEmptyIndexes.length === 1) {
    const onlyVal = (row[nonEmptyIndexes[0]] || '').trim();
    if (!normalizePgValue(onlyVal) && parseStrictNumericCell(onlyVal).value === null) {
      return true;
    }
  }

  return false;
}

function splitSheetTextRows(text: string): string[][] {
  const clean = text.replace(/^\uFEFF/, '');
  const firstLine = clean.split(/\r?\n/, 1)[0] || '';
  if (firstLine.includes('\t') && !firstLine.includes(',')) {
    return clean
      .split(/\r?\n/)
      .filter((line) => line.trim().length > 0)
      .map((line) => line.split('\t').map((c) => c.trim()));
  }
  return parseCsvRows(clean);
}

function normalizeHeader(raw: string): string {
  return raw.trim().toLowerCase().replace(/[^a-z0-9#]+/g, ' ').trim();
}

function recordMatchesLineToken(recordLine: string, sheetTokens: string[]): 'exact' | 'digits' | 'none' {
  if (sheetTokens.length === 0) return 'none';
  const recTokens = extractLineTokens(recordLine);
  for (const st of sheetTokens) {
    if (recTokens.includes(st)) return 'exact';
  }
  const sheetDigits = sheetTokens.map((t) => t.replace(/[A-Z]+$/i, '')).filter(Boolean);
  const recDigits = recTokens.map((t) => t.replace(/[A-Z]+$/i, '')).filter(Boolean);
  for (const sd of sheetDigits) {
    if (recDigits.includes(sd)) return 'digits';
  }
  return 'none';
}

export interface RecordLookupIndex {
  byPg: Map<string, SyncRecordCompact[]>;
  byFactoryPg: Map<string, SyncRecordCompact[]>;
  byFactory: Map<FactoryName, SyncRecordCompact[]>;
  byId: Map<string, SyncRecordCompact>;
}

export function buildRecordLookupIndex(records: SyncRecordCompact[]): RecordLookupIndex {
  const byPg = new Map<string, SyncRecordCompact[]>();
  const byFactoryPg = new Map<string, SyncRecordCompact[]>();
  const byFactory = new Map<FactoryName, SyncRecordCompact[]>();
  const byId = new Map<string, SyncRecordCompact>();

  for (const r of records) {
    byId.set(r.id, r);
    const pgUpper = r.pgNumber.toUpperCase();
    if (pgUpper) {
      let pgList = byPg.get(pgUpper);
      if (!pgList) {
        pgList = [];
        byPg.set(pgUpper, pgList);
      }
      pgList.push(r);

      const facPgKey = `${r.factory}::${pgUpper}`;
      let facPgList = byFactoryPg.get(facPgKey);
      if (!facPgList) {
        facPgList = [];
        byFactoryPg.set(facPgKey, facPgList);
      }
      facPgList.push(r);
    }

    let facList = byFactory.get(r.factory);
    if (!facList) {
      facList = [];
      byFactory.set(r.factory, facList);
    }
    facList.push(r);
  }

  return { byPg, byFactoryPg, byFactory, byId };
}

function findAllMatchingRecordsForPg(
  records: SyncRecordCompact[],
  factory: FactoryName | null,
  pgNumber: string | null,
  lineRaw: string | null,
  extraCodes: string[] = [],
  index?: RecordLookupIndex
): SyncRecordCompact[] {
  let candidates: SyncRecordCompact[] = [];

  if (pgNumber) {
    const pgUpper = pgNumber.toUpperCase();
    if (index) {
      candidates = factory
        ? index.byFactoryPg.get(`${factory}::${pgUpper}`) ?? []
        : index.byPg.get(pgUpper) ?? [];
    } else {
      candidates = records.filter((r) => {
        if (r.pgNumber.toUpperCase() !== pgUpper) return false;
        if (factory && r.factory !== factory) return false;
        return true;
      });
    }
  }

  // Fallback: match by style code tokens (e.g. CS440P, CS440LSP, TLCS440P, or PG digits inside style)
  if (candidates.length === 0 && extraCodes.length > 0) {
    const pool = factory && index ? index.byFactory.get(factory) ?? [] : records;
    candidates = pool.filter((r) => {
      if (factory && r.factory !== factory) return false;
      const upperStyle = r.style.toUpperCase();
      return extraCodes.some((code) => upperStyle.includes(code));
    });
  }

  if (candidates.length === 0) return [];

  const sheetTokens = lineRaw ? extractLineTokens(lineRaw) : [];
  if (sheetTokens.length > 0) {
    const exactLineMatches = candidates.filter(
      (r) => recordMatchesLineToken(r.line, sheetTokens) === 'exact'
    );
    if (exactLineMatches.length > 0) {
      return exactLineMatches;
    }
    const digitLineMatches = candidates.filter(
      (r) => recordMatchesLineToken(r.line, sheetTokens) === 'digits'
    );
    if (digitLineMatches.length > 0) {
      return digitLineMatches;
    }
  }

  return candidates;
}

function findAllRecordsForPgAcrossLines(
  records: SyncRecordCompact[],
  factory: FactoryName | null,
  pgNumber: string | null,
  extraCodes: string[] = [],
  index?: RecordLookupIndex
): SyncRecordCompact[] {
  return findAllMatchingRecordsForPg(records, factory, pgNumber, null, extraCodes, index);
}

function pickMatchingRecord(
  records: SyncRecordCompact[],
  factory: FactoryName | null,
  pgNumber: string | null,
  lineRaw: string | null,
  extraCodes: string[] = []
): SyncRecordCompact | null {
  const pool = findAllMatchingRecordsForPg(records, factory, pgNumber, lineRaw, extraCodes);
  if (pool.length === 0) return null;

  return (
    pool.find((r) => r.isManualRunning && r.orderStatus !== 'Order Closed') ??
    pool.find((r) => r.orderStatus !== 'Order Closed') ??
    pool[0]
  );
}

export interface SheetDateBucketDelta {
  primaryRecordId: string;
  factory: FactoryName;
  line: string;
  pgNumber: string;
  style: string;
  allRecordIds: string[];
  cuttingByDate: Array<[string, number]>;
  cuttingCumulative: boolean;
  inputByDate: Array<[string, number]>;
  inputCumulative: boolean;
  outputByDate: Array<[string, number]>;
  outputCumulative: boolean;
  packingByDate: Array<[string, number]>;
  packingCumulative: boolean;
  orderQty: number | null;
  orderQtyDateIso: string;
  dailyTargetQty: number | null;
  dailyTargetDateIso: string;
  remarks: string[];
  foFullQtyReleased: boolean;
}

export interface ParsedSheetResult {
  entries: DailyCuttingEntry[];
  recordUpdates: RecordSheetPatch[];
  productionRows: NormalizedProductionRow[];
  validationIssues: SheetValidationIssue[];
  unmappedHeaders: string[];
  matchedRows: number;
  unmatchedCount: number;
  sampleUnmatched: string[];
  totalQty: number;
  detectedLayout: 'daily_rows' | 'date_matrix' | 'cumulative_pg' | 'pg_tabs_xlsx';
  dateBuckets?: SheetDateBucketDelta[];
}

export type SheetSyncRole = 'cutting' | 'output' | 'packing';

const KNOWN_HARMLESS_NON_METRIC_HEADER =
  /^(sl|sl#|sl no|sr no|s n|no|#|color|colour|buyer|customer|brand|season|item|category|product|final insp|insp date|inspection date|loading date|shipment date|ship date|etd|eta|week|month|year|day|shift|smv|eff|efficiency|manpower|mp|operator|helper|machine|mc|bal|balance|remain|remaining|short|excess|wip|stock|defect|alter|reject|dhU|remarks|remark|note|notes|comment|status)$/;

export function parseSheetRowsMatrix(params: {
  rows: string[][];
  records: SyncRecordCompact[];
  referenceDateIso: string;
  syncMode: CuttingSheetSyncMode;
  defaultFactory?: FactoryName | null;
  sheetLabel?: string;
  sheetRole?: SheetSyncRole;
  recordIndex?: RecordLookupIndex;
}): ParsedSheetResult {
  const {
    rows,
    records,
    referenceDateIso,
    syncMode,
    defaultFactory,
    sheetLabel,
    sheetRole = 'cutting',
  } = params;
  const recordIndex = params.recordIndex ?? buildRecordLookupIndex(records);
  const isPackingOnlyRole = sheetRole === 'packing';
  const isOutputOnlyRole = sheetRole === 'output';
  const isMetricOnlyRole = isPackingOnlyRole || isOutputOnlyRole;
  const fallbackYear = Number(referenceDateIso.slice(0, 4)) || new Date().getFullYear();
  const displaySheet = sheetLabel || (isPackingOnlyRole ? 'Packing Sheet' : isOutputOnlyRole ? 'Output Sheet' : 'Cutting Sheet');

  if (rows.length < 2) {
    return {
      entries: [],
      recordUpdates: [],
      productionRows: [],
      validationIssues: [],
      unmappedHeaders: [],
      matchedRows: 0,
      unmatchedCount: 0,
      sampleUnmatched: [],
      totalQty: 0,
      detectedLayout: 'daily_rows',
    };
  }

  // Try to infer factory from sheet title / top rows if not supplied
  let inferredFactory = defaultFactory ?? null;
  if (!inferredFactory) {
    for (let i = 0; i < Math.min(5, rows.length); i++) {
      const hint = detectFactoryHintFromText(rows[i].join(' '));
      if (hint) {
        inferredFactory = hint;
        break;
      }
    }
  }

  // Locate header row in first 15 lines using header-name signals (PG#, PO, Line/Floor, Date, Style, Cutting/Output/Packing)
  let headerIdx = -1;
  for (let i = 0; i < Math.min(15, rows.length); i++) {
    const joined = rows[i].map(normalizeHeader).join(' | ');
    const hasPgHeader = /\bpg\b|pg#|pg no|pg number|\bp\s*g\b/.test(joined);
    const hasPoOrStyleOrLine = /\bpo\b|po no|po#|po number|purchase order|\bstyle\b|\bline\b|\bfloor\b|\bdate\b/.test(joined);
    const hasProdCol =
      /cut|pack|packed|packing|output|sew|sewing|prod|production|finish|carton|ctn|poly|qty|pcs|total|ttl|factory|unit|date|line|floor|target|fo/.test(
        joined
      ) || rows[i].some((c) => parseFlexibleSheetDate(c, fallbackYear) !== null);
    if ((hasPgHeader && hasProdCol) || (hasPoOrStyleOrLine && /\b(cut|cutting|output|sew|sewing|pack|packed|packing)\b/.test(joined))) {
      headerIdx = i;
      break;
    }
  }
  if (headerIdx === -1) headerIdx = 0;

  const headers = rows[headerIdx];
  const normHeaders = headers.map(normalizeHeader);

  const findCol = (patterns: RegExp[], excludeIdx = new Set<number>()): number =>
    normHeaders.findIndex((h, idx) => !excludeIdx.has(idx) && patterns.some((p) => p.test(h)));

  const colFactory = findCol([/^factory$/, /^unit$/, /^plant$/, /^fac$/, /factory name/]);
  const colLine = findCol([
    /^line$/,
    /^line no$/,
    /^line#$/,
    /^line number$/,
    /sewing line/,
    /^floor$/,
    /^floor no$/,
    /^floor#$/,
    /line\s*\/?\s*floor/,
    /floor\s*\/?\s*line/,
  ]);
  const colPg = findCol([
    /^pg$/,
    /^pg#$/,
    /^pg no$/,
    /^pg number$/,
    /^pgno$/,
    /^p\s*g$/,
    /^p\s*g#$/,
    /\bpg\b/,
    /\bpg#/,
  ]);
  const colPo = findCol([
    /^po$/,
    /^po#$/,
    /^po no$/,
    /^po number$/,
    /^p\s*o$/,
    /^p\s*o\s*no$/,
    /purchase order/,
    /^order no$/,
    /^order#$/,
  ]);
  const colStyle = findCol([/^des$/, /^style$/, /^style no$/, /^style#$/, /description/, /style name/]);
  const colDate = findCol([
    /^date$/,
    /cutting date/,
    /output date/,
    /sewing date/,
    /prod(?:uction)? date/,
    /packing date/,
    /pack date/,
    /cut date/,
    /entry date/,
    /update date/,
    /^tarikh$/,
  ]);
  const colDailyTarget = findCol([
    /per day target/,
    /daily target/,
    /target day/,
    /target\/day/,
    /target qty/,
    /day target/,
    /daily cap/,
    /^target$/,
  ]);
  const colOrderQtyExplicit = findCol([
    /order qty/,
    /planned qty/,
    /plan qty/,
    /^ttl fo$/,
    /fo qty/,
    /po qty/,
    /ttl order/,
    /total order/,
    /^total qty$/,
    /^ttl qty$/,
  ]);
  const reservedCols = new Set<number>(
    [colFactory, colLine, colPg, colPo, colStyle, colDate, colDailyTarget, colOrderQtyExplicit].filter(
      (x) => x !== -1
    )
  );

  // Strictly separate Cutting vs Output (Sewing Output) vs Packing columns
  const isExcludedCuttingHeader = (h: string): boolean =>
    /\b(sew|sewing|pack|packed|packing|bal|balance|remain|remaining|left|due|short|excess|rate|percent|pct|status|target|plan|order|po|fo)\b/.test(
      h
    );
  const cuttingPatterns: RegExp[] = [
    /today.*cut/,
    /daily.*cut/,
    /cutting\s*output/,
    /cutting\s*qty/,
    /cut\s*qty/,
    /cutting\s*finished/,
    /ttl.*cut/,
    /total.*cut/,
    /cut.*till/,
    /^cutting$/,
    /^cut$/,
  ];
  let colQty = isMetricOnlyRole
    ? -1
    : normHeaders.findIndex(
        (h, idx) =>
          !reservedCols.has(idx) &&
          !isExcludedCuttingHeader(h) &&
          cuttingPatterns.some((p) => p.test(h))
      );

  const isExcludedInputHeader = (h: string): boolean =>
    /\b(sew|sewing|pack|packed|packing|output|bal|balance|remain|remaining|left|due|short|excess|rate|percent|pct|status|target|plan)\b/.test(
      h
    );
  const colCuttingInput = isMetricOnlyRole
    ? -1
    : normHeaders.findIndex(
        (h, idx) =>
          !reservedCols.has(idx) &&
          idx !== colQty &&
          !isExcludedInputHeader(h) &&
          [
            /cutting\s*input/,
            /cut\s*input/,
            /ttl\s*input/,
            /total\s*input/,
            /input\s*qty/,
            /fabric\s*input/,
            /^input$/,
          ].some((p) => p.test(h))
      );
  if (!isMetricOnlyRole && colQty === -1 && colCuttingInput !== -1 && /ttl\s*input/.test(normHeaders[colCuttingInput])) {
    colQty = colCuttingInput;
  }

  const isExcludedPackingHeader = (h: string): boolean =>
    /\b(bal|balance|remain|remaining|left|due|short|excess|rate|percent|pct|status|target|plan|cut|cutting|sew|sewing)\b/.test(
      h
    );
  const packingExclude = new Set([...reservedCols, colQty, colCuttingInput].filter((x) => x !== -1));
  const packingPatterns: RegExp[] = [
    /packing\s*qty/,
    /packed\s*qty/,
    /pack\s*qty/,
    /packing\s*output/,
    /pack\s*output/,
    /packing\s*pcs/,
    /packed\s*pcs/,
    /pack\s*pcs/,
    /ttl\s*pack/,
    /total\s*pack/,
    /cum(?:ulative)?\s*pack/,
    /pack(?:ing|ed)?\s*till/,
    /pack\s*finished/,
    /finished\s*pack/,
    /today.*pack/,
    /daily.*pack/,
    /carton\s*qty/,
    /ctn\s*qty/,
    /poly\s*qty/,
    /^packing$/,
    /^packed$/,
    /^pack$/,
    /^pack\s*-\s*till$/,
  ];
  let colPackingQty = isOutputOnlyRole
    ? -1
    : normHeaders.findIndex(
        (h, idx) =>
          !packingExclude.has(idx) &&
          !isExcludedPackingHeader(h) &&
          packingPatterns.some((p) => p.test(h))
      );
  if (colPackingQty === -1 && isPackingOnlyRole) {
    const genericPackExclude = new Set(
      [colFactory, colLine, colPg, colPo, colStyle, colDate, colDailyTarget].filter((x) => x !== -1)
    );
    colPackingQty = normHeaders.findIndex(
      (h, idx) =>
        !genericPackExclude.has(idx) &&
        !isExcludedPackingHeader(h) &&
        [/^qty$/, /^pcs$/, /^output$/, /^total\s*qty$/, /^ttl\s*qty$/, /^finished\s*qty$/, /^daily\s*qty$/, /^today\s*qty$/, /^ttl$/, /^total$/].some(
          (p) => p.test(h)
        )
    );
  }

  const isExcludedOutputHeader = (h: string): boolean =>
    /\b(bal|balance|remain|remaining|left|due|short|excess|rate|percent|pct|status|target|plan|cut|cutting|pack|packing|packed|est|start|date)\b/.test(
      h
    );
  const outputExclude = new Set(
    [...reservedCols, colQty, colCuttingInput, colPackingQty].filter((x) => x !== -1)
  );
  const outputPatterns: RegExp[] = [
    /sewing\s*output/,
    /sewing\s*qty/,
    /sew\s*output/,
    /sew\s*qty/,
    /line\s*output/,
    /prod(?:uction)?\s*output/,
    /prod(?:uction)?\s*qty/,
    /output\s*qty/,
    /output\s*pcs/,
    /ttl\s*(?:sewing\s*|prod(?:uction)?\s*)?output/,
    /total\s*(?:sewing\s*|prod(?:uction)?\s*)?output/,
    /cum(?:ulative)?\s*(?:sewing\s*|prod(?:uction)?\s*)?output/,
    /output\s*till/,
    /today.*output/,
    /daily.*output/,
    /today.*sew/,
    /daily.*sew/,
    /^output$/,
    /^sew(?:ing)?$/,
    /^output\s*-\s*till$/,
  ];
  let colOutputQty = isPackingOnlyRole
    ? -1
    : normHeaders.findIndex(
        (h, idx) =>
          !outputExclude.has(idx) &&
          !isExcludedOutputHeader(h) &&
          outputPatterns.some((p) => p.test(h))
      );
  if (colOutputQty === -1 && isOutputOnlyRole) {
    const genericOutputExclude = new Set(
      [colFactory, colLine, colPg, colPo, colStyle, colDate, colDailyTarget].filter((x) => x !== -1)
    );
    colOutputQty = normHeaders.findIndex(
      (h, idx) =>
        !genericOutputExclude.has(idx) &&
        !isExcludedPackingHeader(h) &&
        [/^qty$/, /^pcs$/, /^output$/, /^total\s*qty$/, /^ttl\s*qty$/, /^finished\s*qty$/, /^daily\s*qty$/, /^today\s*qty$/, /^ttl$/, /^total$/].some(
          (p) => p.test(h)
        )
    );
  }

  let colOrderQty = colOrderQtyExplicit;
  if (!isMetricOnlyRole) {
    if (colOrderQty === -1 && colQty !== -1) {
      colOrderQty = findCol(
        [/^qty$/],
        new Set([...reservedCols, colQty, colCuttingInput, colOutputQty, colPackingQty].filter((x) => x !== -1))
      );
    } else if (colQty === -1) {
      colQty = findCol(
        [/^qty$/, /^pcs$/],
        new Set([...reservedCols, colCuttingInput, colOutputQty, colPackingQty].filter((x) => x !== -1))
      );
    }
  } else if (colOrderQty === colPackingQty || colOrderQty === colOutputQty) {
    colOrderQty = -1;
  }

  const colFoStatus = isMetricOnlyRole
    ? -1
    : findCol(
        [/fo\s*status/, /fabric\s*status/, /release\s*status/, /fo\s*remark/, /^fo\s*complete/, /^status$/],
        reservedCols
      );
  const colRemarks = isMetricOnlyRole
    ? -1
    : findCol(
        [/remark/, /summary/, /^note$/, /^notes$/, /comment/, /feedback/, /shift/],
        new Set([...reservedCols, colQty, colCuttingInput, colOutputQty, colPackingQty, colOrderQty].filter((x) => x !== -1))
      );

  const dateMatrixCols: Array<{ idx: number; dateIso: string }> = [];
  headers.forEach((h, idx) => {
    if (
      idx === colDate ||
      idx === colPg ||
      idx === colPo ||
      idx === colStyle ||
      idx === colFactory ||
      idx === colLine ||
      idx === colOrderQty ||
      idx === colDailyTarget ||
      idx === colQty ||
      idx === colCuttingInput ||
      idx === colOutputQty ||
      idx === colPackingQty
    ) {
      return;
    }
    const dIso = parseFlexibleSheetDate(h, fallbackYear);
    if (dIso) {
      dateMatrixCols.push({ idx, dateIso: dIso });
    }
  });

  const dateMatrixIdxSet = new Set(dateMatrixCols.map((d) => d.idx));
  const mappedColSet = new Set<number>(
    [
      colFactory,
      colLine,
      colPg,
      colPo,
      colStyle,
      colDate,
      colDailyTarget,
      colOrderQty,
      colQty,
      colCuttingInput,
      colOutputQty,
      colPackingQty,
      colFoStatus,
      colRemarks,
    ].filter((x) => x !== -1)
  );

  const unmappedHeaders: string[] = [];
  const validationIssues: SheetValidationIssue[] = [];
  const pushValidationIssue = (issue: Omit<SheetValidationIssue, 'id'>) => {
    if (validationIssues.length >= 60) return;
    validationIssues.push({
      id: `VAL-${issue.role}-${issue.rowNumber}-${validationIssues.length + 1}`,
      ...issue,
    });
  };

  headers.forEach((rawH, idx) => {
    const trimmed = (rawH || '').trim();
    if (!trimmed) return;
    if (mappedColSet.has(idx) || dateMatrixIdxSet.has(idx)) return;
    const nh = normHeaders[idx];
    if (KNOWN_HARMLESS_NON_METRIC_HEADER.test(nh)) return;
    if (!unmappedHeaders.includes(trimmed)) {
      unmappedHeaders.push(trimmed);
      pushValidationIssue({
        sheetLabel: displaySheet,
        role: sheetRole,
        rowNumber: headerIdx + 1,
        columnName: trimmed,
        reason: 'unmapped_header',
        message: `Unmapped column "${trimmed}" in header row — check spelling or header format.`,
        rawSnippet: trimmed,
      });
    }
  });

  const hasAnyIdentifierCol = colPg !== -1 || colPo !== -1 || colStyle !== -1 || colLine !== -1;
  const hasAnyMetricCol =
    colQty !== -1 ||
    colCuttingInput !== -1 ||
    colOutputQty !== -1 ||
    colPackingQty !== -1 ||
    colOrderQty !== -1 ||
    colDailyTarget !== -1 ||
    colRemarks !== -1 ||
    colFoStatus !== -1 ||
    dateMatrixCols.length > 0;

  if (!hasAnyIdentifierCol) {
    throw new Error(
      `Could not find an identifier column (PG#, PO, Style, or Line)${sheetLabel ? ` in "${sheetLabel}"` : ''}.`
    );
  }
  if (!hasAnyMetricCol) {
    throw new Error(
      `Could not find Cutting Qty, Output Qty, Packing Qty, Order Qty, Daily Target, or Remarks columns${sheetLabel ? ` in "${sheetLabel}"` : ''}.`
    );
  }

  const useMatrix = isPackingOnlyRole
    ? dateMatrixCols.length >= 2 && colPackingQty === -1 && colDate === -1
    : isOutputOnlyRole
      ? dateMatrixCols.length >= 2 && colOutputQty === -1 && colDate === -1
      : dateMatrixCols.length >= 2 && (colQty === -1 || syncMode === 'daily_rows') && colDate === -1;

  const isCumulativeCol =
    syncMode === 'cumulative_pg' ||
    (colQty !== -1 &&
      /(ttl|total|till|cum|finished|ttl input)/.test(normHeaders[colQty]) &&
      !/(daily|today)/.test(normHeaders[colQty]));
  const isInputCumulativeCol =
    syncMode === 'cumulative_pg' ||
    (colCuttingInput !== -1 &&
      /(ttl|total|till|cum|input)/.test(normHeaders[colCuttingInput]) &&
      !/(daily|today)/.test(normHeaders[colCuttingInput]));
  const isOutputCumulativeCol =
    colDate !== -1 &&
    (syncMode === 'cumulative_pg' ||
      (colOutputQty !== -1 &&
        /(ttl|total|till|cum|finished|output|sew)/.test(normHeaders[colOutputQty]) &&
        !/(daily|today)/.test(normHeaders[colOutputQty])));
  const isPackingCumulativeCol =
    colDate !== -1 &&
    (syncMode === 'cumulative_pg' ||
      (colPackingQty !== -1 &&
        /(ttl|total|till|cum|finished|packed|stock)/.test(normHeaders[colPackingQty]) &&
        !/(daily|today)/.test(normHeaders[colPackingQty])));

  const detectedLayout: ParsedSheetResult['detectedLayout'] = useMatrix
    ? 'date_matrix'
    : colDate !== -1 &&
        !(isPackingOnlyRole
          ? isPackingCumulativeCol
          : isOutputOnlyRole
            ? isOutputCumulativeCol
            : isCumulativeCol)
      ? 'daily_rows'
      : 'cumulative_pg';

  interface GroupedPgData {
    primaryRecord: SyncRecordCompact;
    allRecordIds: Set<string>;
    cuttingByDate: Map<string, number>;
    latestCuttingDateIso: string;
    inputByDate: Map<string, number>;
    latestInputDateIso: string;
    outputByDate: Map<string, number>;
    latestOutputDateIso: string;
    packingByDate: Map<string, number>;
    latestPackingDateIso: string;
    orderQty: number | null;
    orderQtyDateIso: string;
    dailyTargetQty: number | null;
    dailyTargetDateIso: string;
    remarks: Set<string>;
    foFullQtyReleased: boolean;
  }

  const groupedByPrimaryId = new Map<string, GroupedPgData>();
  const collectedProductionRows: NormalizedProductionRow[] = [];
  const nowIso = new Date().toISOString();

  let matchedRows = 0;
  let unmatchedCount = 0;
  const sampleUnmatched: string[] = [];

  for (let r = headerIdx + 1; r < rows.length; r++) {
    const row = rows[r];
    if (isIgnorableSummaryOrHeaderRow(row, normHeaders)) continue;

    const excelRowNum = r + 1;
    const rawPg = colPg !== -1 ? row[colPg] || '' : '';
    const pgNumber = normalizePgValue(rawPg);
    const rawStyle = colStyle !== -1 ? row[colStyle] || '' : '';
    const rawPo = colPo !== -1 ? row[colPo] || '' : '';
    const rawLine = colLine !== -1 ? row[colLine] || '' : '';
    const rawFactory = colFactory !== -1 ? row[colFactory] || '' : '';

    const normLine = normalizeIdentifierString(rawLine);
    const normStyle = normalizeIdentifierString(rawStyle);
    const normPo = normalizeIdentifierString(rawPo);
    const factory = normalizeFactoryValue(rawFactory) ?? inferredFactory ?? null;

    const extraCodes = extractExtraStyleCodeTokens(`${rawPg} ${rawStyle}`);

    const rawDateCell = colDate !== -1 ? (row[colDate] || '').trim() : '';
    const parsedDate =
      colDate !== -1 ? parseFlexibleSheetDate(rawDateCell, fallbackYear) : null;

    // Validate numeric cells strictly and collect any invalid-number alerts before skipping
    const cutParsed =
      colQty !== -1 ? parseStrictNumericCell(row[colQty] || '') : { value: null, invalid: false };
    const inputParsed =
      colCuttingInput !== -1 && colCuttingInput !== colQty
        ? parseStrictNumericCell(row[colCuttingInput] || '')
        : { value: null, invalid: false };
    const outParsed =
      colOutputQty !== -1
        ? parseStrictNumericCell(row[colOutputQty] || '')
        : { value: null, invalid: false };
    const packParsed =
      colPackingQty !== -1
        ? parseStrictNumericCell(row[colPackingQty] || '')
        : { value: null, invalid: false };
    const ordParsed =
      colOrderQty !== -1
        ? parseStrictNumericCell(row[colOrderQty] || '')
        : { value: null, invalid: false };
    const tgtParsed =
      colDailyTarget !== -1
        ? parseStrictNumericCell(row[colDailyTarget] || '')
        : { value: null, invalid: false };

    const checkInvalidNumber = (
      colIdx: number,
      parsedCell: { value: number | null; invalid: boolean }
    ) => {
      if (colIdx !== -1 && parsedCell.invalid) {
        pushValidationIssue({
          sheetLabel: displaySheet,
          role: sheetRole,
          rowNumber: excelRowNum,
          columnName: headers[colIdx] || `Col ${colIdx + 1}`,
          reason: 'invalid_number',
          message: `Invalid numeric value "${row[colIdx]}" in "${headers[colIdx] || 'Qty'}".`,
          rawSnippet: (row[colIdx] || '').trim().slice(0, 60),
        });
      }
    };
    checkInvalidNumber(colQty, cutParsed);
    checkInvalidNumber(colCuttingInput, inputParsed);
    checkInvalidNumber(colOutputQty, outParsed);
    checkInvalidNumber(colPackingQty, packParsed);
    checkInvalidNumber(colOrderQty, ordParsed);
    checkInvalidNumber(colDailyTarget, tgtParsed);

    const hasRowIdentifiers = Boolean(pgNumber || normPo || normStyle || normLine || extraCodes.length > 0);
    const hasRowQuantities =
      cutParsed.value !== null ||
      inputParsed.value !== null ||
      outParsed.value !== null ||
      packParsed.value !== null;

    if (!hasRowIdentifiers && !hasRowQuantities) continue;

    if (colDate !== -1 && !parsedDate && (hasRowQuantities || pgNumber || normPo)) {
      pushValidationIssue({
        sheetLabel: displaySheet,
        role: sheetRole,
        rowNumber: excelRowNum,
        columnName: headers[colDate] || 'Date',
        reason: 'missing_date',
        message: rawDateCell
          ? `Unrecognized date "${rawDateCell}" (expected YYYY-MM-DD / DD-MMM-YY).`
          : 'Missing required date on production row.',
        rawSnippet: rawDateCell.slice(0, 60) || '(blank)',
      });
    }

    const rowDateIso = parsedDate || (colDate === -1 ? referenceDateIso : null);

    // Emit normalized composite-key production rows (strictly separated cuttingQty, outputQty, packingQty)
    if (useMatrix && hasRowIdentifiers) {
      for (const dc of dateMatrixCols) {
        const cellParsed = parseStrictNumericCell(row[dc.idx] || '');
        if (cellParsed.invalid) {
          pushValidationIssue({
            sheetLabel: displaySheet,
            role: sheetRole,
            rowNumber: excelRowNum,
            columnName: headers[dc.idx] || dc.dateIso,
            reason: 'invalid_number',
            message: `Invalid numeric value "${row[dc.idx]}" under date ${dc.dateIso}.`,
            rawSnippet: (row[dc.idx] || '').trim().slice(0, 60),
          });
          continue;
        }
        if (cellParsed.value === null) continue;
        const cQty = !isMetricOnlyRole ? cellParsed.value : null;
        const oQty = isOutputOnlyRole ? cellParsed.value : null;
        const pQty = isPackingOnlyRole ? cellParsed.value : null;
        const key = buildProductionRowKey(dc.dateIso, normLine, normStyle, normPo);
        const prodRowBase = {
          key,
          dateIso: dc.dateIso,
          factory: (factory ?? '') as FactoryName | '',
          line: normLine,
          style: normStyle,
          po: normPo,
          pgNumber: pgNumber ?? '',
          cuttingQty: cQty,
          outputQty: oQty,
          packingQty: pQty,
          updatedAtIso: nowIso,
        };
        collectedProductionRows.push({
          ...prodRowBase,
          rowHash: computeProductionRowHash(prodRowBase),
        });
      }
    } else if (rowDateIso && (hasRowQuantities || hasRowIdentifiers)) {
      const cQty = !isMetricOnlyRole ? cutParsed.value : null;
      const oQty = !isPackingOnlyRole ? outParsed.value : null;
      const pQty = !isOutputOnlyRole ? packParsed.value : null;
      if (cQty !== null || oQty !== null || pQty !== null) {
        const key = buildProductionRowKey(rowDateIso, normLine, normStyle, normPo);
        const prodRowBase = {
          key,
          dateIso: rowDateIso,
          factory: (factory ?? '') as FactoryName | '',
          line: normLine,
          style: normStyle,
          po: normPo,
          pgNumber: pgNumber ?? '',
          cuttingQty: cQty,
          outputQty: oQty,
          packingQty: pQty,
          updatedAtIso: nowIso,
        };
        collectedProductionRows.push({
          ...prodRowBase,
          rowHash: computeProductionRowHash(prodRowBase),
        });
      }
    }

    // Legacy Master Plan record matching (requires PG# or extra style codes)
    if (!pgNumber && extraCodes.length === 0) continue;

    const lineRawForMatch = rawLine || null;
    const allMatched = findAllMatchingRecordsForPg(
      records,
      factory,
      pgNumber,
      lineRawForMatch,
      extraCodes,
      recordIndex
    );
    const primaryRecord =
      allMatched.find((rec) => rec.isManualRunning && rec.orderStatus !== 'Order Closed') ??
      allMatched.find((rec) => rec.orderStatus !== 'Order Closed') ??
      allMatched[0] ??
      null;

    if (!primaryRecord) {
      unmatchedCount += 1;
      if (sampleUnmatched.length < 6) {
        sampleUnmatched.push(
          `${factory ?? 'Any Factory'} · ${pgNumber || extraCodes[0] || rawPg}${lineRawForMatch ? ` (Line ${lineRawForMatch})` : ''}`
        );
      }
      continue;
    }

    const effectiveDateIso = rowDateIso || referenceDateIso;
    const isPgSummarySheet = Boolean(
      sheetLabel && /summary|status|report/i.test(sheetLabel)
    );
    const updateTargets =
      isPgSummarySheet || !lineRawForMatch
        ? findAllRecordsForPgAcrossLines(records, factory, pgNumber, extraCodes, recordIndex)
        : allMatched;

    let grp = groupedByPrimaryId.get(primaryRecord.id);
    if (!grp) {
      grp = {
        primaryRecord,
        allRecordIds: new Set(updateTargets.map((rec) => rec.id)),
        cuttingByDate: new Map<string, number>(),
        latestCuttingDateIso: '',
        inputByDate: new Map<string, number>(),
        latestInputDateIso: '',
        outputByDate: new Map<string, number>(),
        latestOutputDateIso: '',
        packingByDate: new Map<string, number>(),
        latestPackingDateIso: '',
        orderQty: null,
        orderQtyDateIso: '',
        dailyTargetQty: null,
        dailyTargetDateIso: '',
        remarks: new Set<string>(),
        foFullQtyReleased: false,
      };
      groupedByPrimaryId.set(primaryRecord.id, grp);
    } else {
      for (const rec of updateTargets) grp.allRecordIds.add(rec.id);
    }

    const rowRemark = colRemarks !== -1 ? (row[colRemarks] || '').trim() : '';
    const rowFoStatus = colFoStatus !== -1 ? (row[colFoStatus] || '').trim() : '';
    if (rowFoStatus) grp.remarks.add(rowFoStatus);
    if (rowRemark) grp.remarks.add(rowRemark);
    if (
      detectFullQtyReleasedFromText(rowRemark) ||
      detectFullQtyReleasedFromText(rowFoStatus)
    ) {
      grp.foFullQtyReleased = true;
    }

    if (colOrderQty !== -1 && ordParsed.value && ordParsed.value > 0 && effectiveDateIso >= grp.orderQtyDateIso) {
      grp.orderQty = ordParsed.value;
      grp.orderQtyDateIso = effectiveDateIso;
    }

    if (colDailyTarget !== -1 && tgtParsed.value && tgtParsed.value > 0 && effectiveDateIso >= grp.dailyTargetDateIso) {
      grp.dailyTargetQty = tgtParsed.value;
      grp.dailyTargetDateIso = effectiveDateIso;
    }

    if (colCuttingInput !== -1 && colCuttingInput !== colQty && inputParsed.value !== null && inputParsed.value > 0) {
      const inQty = inputParsed.value;
      const prevInVal = grp.inputByDate.get(effectiveDateIso) ?? 0;
      grp.inputByDate.set(
        effectiveDateIso,
        isInputCumulativeCol ? Math.max(prevInVal, inQty) : prevInVal + inQty
      );
      if (!grp.latestInputDateIso || effectiveDateIso > grp.latestInputDateIso) {
        grp.latestInputDateIso = effectiveDateIso;
      }
    }

    if (colOutputQty !== -1 && outParsed.value !== null && outParsed.value > 0) {
      const outQty = outParsed.value;
      const prevOutVal = grp.outputByDate.get(effectiveDateIso) ?? 0;
      grp.outputByDate.set(
        effectiveDateIso,
        isOutputCumulativeCol ? Math.max(prevOutVal, outQty) : prevOutVal + outQty
      );
      if (!grp.latestOutputDateIso || effectiveDateIso > grp.latestOutputDateIso) {
        grp.latestOutputDateIso = effectiveDateIso;
      }
    }

    if (colPackingQty !== -1 && packParsed.value !== null && packParsed.value > 0) {
      const packQty = packParsed.value;
      const prevPackVal = grp.packingByDate.get(effectiveDateIso) ?? 0;
      grp.packingByDate.set(
        effectiveDateIso,
        isPackingCumulativeCol ? Math.max(prevPackVal, packQty) : prevPackVal + packQty
      );
      if (!grp.latestPackingDateIso || effectiveDateIso > grp.latestPackingDateIso) {
        grp.latestPackingDateIso = effectiveDateIso;
      }
    }

    if (useMatrix) {
      let rowHadQty = false;
      for (const dc of dateMatrixCols) {
        const qty = parseNumericCell(row[dc.idx] || '');
        if (!qty) continue;
        rowHadQty = true;
        if (isPackingOnlyRole) {
          const prevPackVal = grp.packingByDate.get(dc.dateIso) ?? 0;
          grp.packingByDate.set(
            dc.dateIso,
            isPackingCumulativeCol ? Math.max(prevPackVal, qty) : prevPackVal + qty
          );
          if (!grp.latestPackingDateIso || dc.dateIso > grp.latestPackingDateIso) {
            grp.latestPackingDateIso = dc.dateIso;
          }
        } else if (isOutputOnlyRole) {
          const prevOutVal = grp.outputByDate.get(dc.dateIso) ?? 0;
          grp.outputByDate.set(
            dc.dateIso,
            isOutputCumulativeCol ? Math.max(prevOutVal, qty) : prevOutVal + qty
          );
          if (!grp.latestOutputDateIso || dc.dateIso > grp.latestOutputDateIso) {
            grp.latestOutputDateIso = dc.dateIso;
          }
        } else {
          const prevDateVal = grp.cuttingByDate.get(dc.dateIso) ?? 0;
          grp.cuttingByDate.set(
            dc.dateIso,
            isCumulativeCol ? Math.max(prevDateVal, qty) : prevDateVal + qty
          );
          if (!grp.latestCuttingDateIso || dc.dateIso > grp.latestCuttingDateIso) {
            grp.latestCuttingDateIso = dc.dateIso;
          }
        }
      }
      if (rowHadQty) matchedRows += 1;
      continue;
    }

    if (colQty !== -1) {
      const qty = cutParsed.value && cutParsed.value > 0 ? cutParsed.value : null;
      if (qty) {
        matchedRows += 1;
        const prevDateVal = grp.cuttingByDate.get(effectiveDateIso) ?? 0;
        grp.cuttingByDate.set(
          effectiveDateIso,
          isCumulativeCol ? Math.max(prevDateVal, qty) : prevDateVal + qty
        );
        if (!grp.latestCuttingDateIso || effectiveDateIso > grp.latestCuttingDateIso) {
          grp.latestCuttingDateIso = effectiveDateIso;
        }
      } else if (
        grp.orderQty ||
        grp.dailyTargetQty ||
        grp.inputByDate.size > 0 ||
        grp.outputByDate.size > 0 ||
        grp.packingByDate.size > 0 ||
        rowRemark ||
        rowFoStatus
      ) {
        matchedRows += 1;
      }
    } else if (
      grp.orderQty ||
      grp.dailyTargetQty ||
      grp.inputByDate.size > 0 ||
      grp.outputByDate.size > 0 ||
      grp.packingByDate.size > 0 ||
      rowRemark ||
      rowFoStatus
    ) {
      matchedRows += 1;
    }
  }

  const entries: DailyCuttingEntry[] = [];
  const recordUpdates: RecordSheetPatch[] = [];
  let totalQty = 0;

  for (const grp of groupedByPrimaryId.values()) {
    const joinedRemark = Array.from(grp.remarks).join(' · ').trim();
    let finalCuttingInputQty: number | null = null;
    if (!isMetricOnlyRole && grp.inputByDate.size > 0) {
      const latestInDate =
        grp.latestInputDateIso || Array.from(grp.inputByDate.keys()).sort().pop() || referenceDateIso;
      if (isInputCumulativeCol) {
        finalCuttingInputQty = grp.inputByDate.get(latestInDate) ?? null;
      } else {
        let sum = 0;
        for (const q of grp.inputByDate.values()) sum += q;
        finalCuttingInputQty = sum;
      }
    }
    let finalOutputQty: number | null = null;
    if (!isPackingOnlyRole && grp.outputByDate.size > 0) {
      const latestOutDate =
        grp.latestOutputDateIso || Array.from(grp.outputByDate.keys()).sort().pop() || referenceDateIso;
      if (isOutputCumulativeCol) {
        finalOutputQty = grp.outputByDate.get(latestOutDate) ?? null;
      } else {
        let sum = 0;
        for (const q of grp.outputByDate.values()) sum += q;
        finalOutputQty = sum;
      }
    }
    let finalPackingQty: number | null = null;
    if (!isOutputOnlyRole && grp.packingByDate.size > 0) {
      const latestPackDate =
        grp.latestPackingDateIso || Array.from(grp.packingByDate.keys()).sort().pop() || referenceDateIso;
      if (isPackingCumulativeCol) {
        finalPackingQty = grp.packingByDate.get(latestPackDate) ?? null;
      } else {
        let sum = 0;
        for (const q of grp.packingByDate.values()) sum += q;
        finalPackingQty = sum;
      }
    }

    if (
      (!isMetricOnlyRole && (grp.orderQty !== null || grp.dailyTargetQty !== null || finalCuttingInputQty !== null || joinedRemark.length > 0 || grp.foFullQtyReleased)) ||
      finalOutputQty !== null ||
      finalPackingQty !== null
    ) {
      recordUpdates.push({
        primaryRecordId: grp.primaryRecord.id,
        recordIds: Array.from(grp.allRecordIds),
        plannedQty: isMetricOnlyRole ? null : grp.orderQty,
        dailyTargetQty: isMetricOnlyRole ? null : grp.dailyTargetQty,
        cuttingInputQty: isMetricOnlyRole ? null : finalCuttingInputQty,
        outputQty: finalOutputQty,
        packingQty: finalPackingQty,
        sheetRemark: !isMetricOnlyRole && joinedRemark ? joinedRemark : undefined,
        foFullQtyReleased: isMetricOnlyRole ? false : grp.foFullQtyReleased,
      });
    }

    if (grp.cuttingByDate.size > 0) {
      const latestDate =
        grp.latestCuttingDateIso ||
        Array.from(grp.cuttingByDate.keys()).sort().pop() ||
        referenceDateIso;

      let finalCuttingQty = 0;
      if (isCumulativeCol) {
        finalCuttingQty = grp.cuttingByDate.get(latestDate) ?? 0;
      } else {
        for (const q of grp.cuttingByDate.values()) {
          finalCuttingQty += q;
        }
      }

      if (finalCuttingQty > 0) {
        totalQty += finalCuttingQty;
        const note = Array.from(grp.remarks).join(' · ');
        entries.push({
          id: `SHEET-${grp.primaryRecord.id}-${latestDate}`,
          dateIso: latestDate,
          recordId: grp.primaryRecord.id,
          factory: grp.primaryRecord.factory,
          line: grp.primaryRecord.line,
          pgNumber: grp.primaryRecord.pgNumber,
          style: grp.primaryRecord.style,
          cuttingQty: finalCuttingQty,
          remarks: note
            ? `Latest Total Cut (${latestDate}) · ${note}`
            : `Latest Total Cut (${latestDate})`,
          source: 'sheet',
        });
      }
    }
  }

  entries.sort((a, b) => b.dateIso.localeCompare(a.dateIso));

  const mergedProdRows = mergeProductionRowsList(
    collectedProductionRows,
    !(isCumulativeCol || isOutputCumulativeCol || isPackingCumulativeCol)
  );

  const dateBuckets: SheetDateBucketDelta[] = [];
  for (const grp of groupedByPrimaryId.values()) {
    dateBuckets.push({
      primaryRecordId: grp.primaryRecord.id,
      factory: grp.primaryRecord.factory,
      line: grp.primaryRecord.line,
      pgNumber: grp.primaryRecord.pgNumber,
      style: grp.primaryRecord.style,
      allRecordIds: Array.from(grp.allRecordIds),
      cuttingByDate: Array.from(grp.cuttingByDate.entries()),
      cuttingCumulative: isCumulativeCol,
      inputByDate: Array.from(grp.inputByDate.entries()),
      inputCumulative: isInputCumulativeCol,
      outputByDate: Array.from(grp.outputByDate.entries()),
      outputCumulative: isOutputCumulativeCol,
      packingByDate: Array.from(grp.packingByDate.entries()),
      packingCumulative: isPackingCumulativeCol,
      orderQty: isMetricOnlyRole ? null : grp.orderQty,
      orderQtyDateIso: grp.orderQtyDateIso,
      dailyTargetQty: isMetricOnlyRole ? null : grp.dailyTargetQty,
      dailyTargetDateIso: grp.dailyTargetDateIso,
      remarks: !isMetricOnlyRole ? Array.from(grp.remarks) : [],
      foFullQtyReleased: isMetricOnlyRole ? false : grp.foFullQtyReleased,
    });
  }

  return {
    entries,
    recordUpdates,
    productionRows: mergedProdRows,
    validationIssues,
    unmappedHeaders,
    matchedRows,
    unmatchedCount,
    sampleUnmatched,
    totalQty,
    detectedLayout,
    dateBuckets,
  };
}

export function parseOnlineCuttingSheetCsv(params: {
  csvText: string;
  records: SyncRecordCompact[];
  referenceDateIso: string;
  syncMode: CuttingSheetSyncMode;
  defaultFactory?: FactoryName;
  sheetRole?: SheetSyncRole;
  sheetLabel?: string;
  recordIndex?: RecordLookupIndex;
}): ParsedSheetResult {
  const rows = splitSheetTextRows(params.csvText);
  return parseSheetRowsMatrix({
    rows,
    records: params.records,
    referenceDateIso: params.referenceDateIso,
    syncMode: params.syncMode,
    defaultFactory: params.defaultFactory ?? null,
    sheetLabel: params.sheetLabel,
    sheetRole: params.sheetRole ?? 'cutting',
    recordIndex: params.recordIndex,
  });
}

function extractExcelCellString(rawValue: ExcelJS.CellValue): string {
  if (rawValue === null || rawValue === undefined) return '';
  if (rawValue instanceof Date) {
    const iso = toIsoDate(
      rawValue.getUTCFullYear(),
      rawValue.getUTCMonth(),
      rawValue.getUTCDate()
    );
    return iso ?? '';
  }
  if (typeof rawValue === 'object') {
    const obj = rawValue as unknown as Record<string, unknown>;
    if ('error' in obj && obj.error !== undefined) return '';
    if ('result' in obj) {
      return extractExcelCellString(obj.result as ExcelJS.CellValue);
    }
    if ('richText' in obj && Array.isArray(obj.richText)) {
      return obj.richText
        .map((part: { text?: string }) => part?.text ?? '')
        .join('')
        .trim();
    }
    if ('text' in obj && typeof obj.text === 'string') {
      return obj.text.trim();
    }
    if ('hyperlink' in obj && typeof obj.hyperlink === 'string') {
      return String(obj.text ?? obj.hyperlink).trim();
    }
    return '';
  }
  if (typeof rawValue === 'number') {
    if (!Number.isFinite(rawValue)) return '';
    return String(rawValue);
  }
  return String(rawValue).trim();
}

function worksheetToStringMatrix(ws: ExcelJS.Worksheet, maxCols = 40): string[][] {
  const colCount = Math.min(Math.max(ws.actualColumnCount || ws.columnCount || 1, 1), maxCols);
  const rows: string[][] = [];
  ws.eachRow({ includeEmpty: false }, (row) => {
    const cells: string[] = [];
    let hasValue = false;
    for (let c = 1; c <= colCount; c++) {
      const str = extractExcelCellString(row.getCell(c).value);
      if (str) hasValue = true;
      cells.push(str);
    }
    if (hasValue) {
      rows.push(cells);
    }
  });
  return rows;
}

export async function parseOnlineCuttingXlsxBuffer(params: {
  buffer: Buffer;
  records: PlanningRecord[];
  referenceDateIso: string;
  syncMode: CuttingSheetSyncMode;
  defaultFactory?: FactoryName | null;
  sourceLabel?: string;
  sheetRole?: SheetSyncRole;
}): Promise<ParsedSheetResult> {
  const {
    buffer,
    records,
    referenceDateIso,
    syncMode,
    sourceLabel,
    sheetRole = 'cutting',
  } = params;
  const recordIndex = buildRecordLookupIndex(records);
  const isPackingOnlyRole = sheetRole === 'packing';
  const isOutputOnlyRole = sheetRole === 'output';
  const isMetricOnlyRole = isPackingOnlyRole || isOutputOnlyRole;
  const fallbackYear = Number(referenceDateIso.slice(0, 4)) || new Date().getFullYear();

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer as unknown as Parameters<typeof wb.xlsx.load>[0]);

  let inferredFactory: FactoryName | null = params.defaultFactory ?? null;
  if (!inferredFactory && sourceLabel) {
    inferredFactory = detectFactoryHintFromText(sourceLabel);
  }
  if (!inferredFactory) {
    for (const ws of wb.worksheets.slice(0, 5)) {
      const nameHint = detectFactoryHintFromText(ws.name);
      if (nameHint) {
        inferredFactory = nameHint;
        break;
      }
      for (let r = 1; r <= Math.min(4, ws.rowCount); r++) {
        const row = ws.getRow(r);
        let joined = '';
        for (let c = 1; c <= Math.min(10, ws.columnCount); c++) {
          const s = extractExcelCellString(row.getCell(c).value);
          if (s) joined += ` ${s}`;
        }
        const rowHint = detectFactoryHintFromText(joined);
        if (rowHint) {
          inferredFactory = rowHint;
          break;
        }
      }
      if (inferredFactory) break;
    }
  }

  const latestEntryByRecord = new Map<
    string,
    {
      record: SyncRecordCompact;
      dateIso: string;
      qty: number;
      remarks: Set<string>;
    }
  >();
  const recordPatchMap = new Map<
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
  const handledPgRecords = new Set<string>();
  const allProductionRows: NormalizedProductionRow[] = [];
  const allValidationIssues: SheetValidationIssue[] = [];
  const allUnmappedHeaders: string[] = [];

  let matchedRows = 0;
  let unmatchedCount = 0;
  const sampleUnmatched: string[] = [];
  const handledSheetIds = new Set<number>();
  let usedPgTabLayout = false;

  // PASS 1: Individual PG# follow-up tabs (e.g., "PG#36280 Motion Short" with Order Qty, Daily Target, & Daily Cutting)
  for (const ws of wb.worksheets) {
    const wsNameUpper = ws.name.toUpperCase();
    if (wsNameUpper === 'NOTE' || wsNameUpper === 'NOTES') continue;

    let pgFromMeta: string | null = null;
    let lineFromMeta: string | null = null;
    let styleFromMeta = '';
    let dailyTargetFromMeta: number | null = null;
    let topDateIso: string | null = null;
    let remarkFromMeta = '';
    let releasedFromMeta = false;

    let outputFromMeta: number | null = null;
    let packFromMeta: number | null = null;
    for (let r = 1; r <= Math.min(10, ws.rowCount); r++) {
      const row = ws.getRow(r);
      const k = extractExcelCellString(row.getCell(1).value).toLowerCase();
      const v = extractExcelCellString(row.getCell(2).value);
      if (k === 'pg' || k === 'pg#' || k === 'pg no') {
        pgFromMeta = normalizePgValue(v);
      } else if (k === 'line' || k === 'line no') {
        lineFromMeta = v;
      } else if (k === 'des' || k === 'style') {
        styleFromMeta = v;
      } else if (/per\s*day\s*target|daily\s*target|target\s*\/?\s*day/.test(k)) {
        const tVal = parseNumericCell(v);
        if (tVal) dailyTargetFromMeta = tVal;
      } else if (
        /^(output|output\s*qty|sewing\s*output|sew\s*output|prod(?:uction)?\s*output|ttl\s*output|total\s*output|output\s*till)$/.test(k)
      ) {
        const oVal = parseNumericCell(v);
        if (oVal) outputFromMeta = oVal;
      } else if (
        /^(packing|packed|packing\s*qty|packed\s*qty|ttl\s*pack|total\s*pack|pack\s*till)$/.test(k)
      ) {
        const pVal = parseNumericCell(v);
        if (pVal) packFromMeta = pVal;
      } else if (/remark|fo\s*status|release\s*status|summary/.test(k) && v) {
        remarkFromMeta = remarkFromMeta ? `${remarkFromMeta} · ${v}` : v;
        if (detectFullQtyReleasedFromText(v)) {
          releasedFromMeta = true;
        }
      }

      if (!topDateIso && r <= 4) {
        const maxC = Math.min(Math.max(ws.columnCount, 12), 16);
        for (let c = 1; c < maxC; c++) {
          const lbl = extractExcelCellString(row.getCell(c).value).toLowerCase();
          if (lbl === 'date' || lbl === 'update date') {
            const dIso = parseFlexibleSheetDate(
              extractExcelCellString(row.getCell(c + 1).value),
              fallbackYear
            );
            if (dIso) {
              topDateIso = dIso;
              break;
            }
          }
        }
      }
    }

    const pgFromTabName = normalizePgValue(ws.name);
    const pgNumber = pgFromMeta ?? pgFromTabName;
    const extraCodes = extractExtraStyleCodeTokens(`${ws.name} ${styleFromMeta}`);

    // Scan PO table header (Qty, Cut - till, Output - till, & Pack - till) and Po Data TTL / Daywise date rows
    let poHeaderRow = -1;
    let poQtyCol = -1;
    let poCutCol = -1;
    let poOutCol = -1;
    let poPackCol = -1;
    let poTtlQty: number | null = null;
    let poTtlCut: number | null = null;
    let poTtlOutput: number | null = null;
    let poTtlPack: number | null = null;
    let daywiseTotalCut: number | null = null;
    let poSumQty = 0;
    let poSumCut = 0;
    let poSumOutput = 0;
    let poSumPack = 0;

    // Scan Daily Cutting / Output / Packing table header (e.g. "DATE/Line | Daily Cutting | Daily Output | Daily Packing | Daily Target...")
    let dailyHeaderRow = -1;
    let dailyHeaderIsCumulative = false;
    let dateColIdx = 1;
    let cutColIdx = -1;
    let cutInputColIdx = -1;
    let cutInputIsCumulative = false;
    let outColIdx = -1;
    let outIsCumulative = false;
    let packColIdx = -1;
    let packIsCumulative = false;
    let dailyTargetColIdx = -1;

    ws.eachRow({ includeEmpty: false }, (row, r) => {
      const maxC = Math.min(Math.max(ws.columnCount, 8), 16);
      const cellTexts: string[] = [];
      for (let c = 1; c <= maxC; c++) {
        cellTexts.push(normalizeHeader(extractExcelCellString(row.getCell(c).value)));
      }
      const c1Lower = cellTexts[0] || '';

      if (poHeaderRow === -1 && r >= 7 && r <= 20) {
        const qCol = cellTexts.findIndex((t) => t === 'qty' || t === 'order qty' || t === 'po qty');
        const cCol = cellTexts.findIndex((t) =>
          /^(cut till|cut - till|ttl cut|total cut|cut qty)$/.test(t)
        );
        const oCol = cellTexts.findIndex((t) =>
          /^(output till|output - till|ttl output|total output|output qty|sewing output|sew output|output)$/.test(t)
        );
        const pCol = cellTexts.findIndex((t) =>
          /^(pack till|pack - till|ttl pack|total pack|packing qty|packed qty|packing|packed)$/.test(t)
        );
        if (qCol !== -1 && (cellTexts.includes('po') || cellTexts.includes('color') || cCol !== -1 || oCol !== -1 || pCol !== -1)) {
          poHeaderRow = r;
          poQtyCol = qCol + 1;
          poCutCol = cCol !== -1 ? cCol + 1 : -1;
          poOutCol = oCol !== -1 ? oCol + 1 : -1;
          poPackCol = pCol !== -1 ? pCol + 1 : -1;
        }
      }

      if (c1Lower.includes('po data ttl')) {
        if (poQtyCol !== -1) {
          const qVal = parseNumericCell(extractExcelCellString(row.getCell(poQtyCol).value));
          if (qVal) poTtlQty = qVal;
        }
        if (poCutCol !== -1) {
          const cVal = parseNumericCell(extractExcelCellString(row.getCell(poCutCol).value));
          if (cVal) poTtlCut = cVal;
        }
        if (poOutCol !== -1) {
          const oVal = parseNumericCell(extractExcelCellString(row.getCell(poOutCol).value));
          if (oVal) poTtlOutput = oVal;
        }
        if (poPackCol !== -1) {
          const pVal = parseNumericCell(extractExcelCellString(row.getCell(poPackCol).value));
          if (pVal) poTtlPack = pVal;
        }
      } else if (c1Lower.includes('daywise date')) {
        const dVal = parseNumericCell(extractExcelCellString(row.getCell(2).value));
        if (dVal) daywiseTotalCut = dVal;
      } else if (
        poHeaderRow !== -1 &&
        dailyHeaderRow === -1 &&
        r > poHeaderRow &&
        poQtyCol !== -1 &&
        !c1Lower.includes('date line')
      ) {
        const qVal = parseNumericCell(extractExcelCellString(row.getCell(poQtyCol).value));
        if (qVal) poSumQty += qVal;
        if (poCutCol !== -1) {
          const cVal = parseNumericCell(extractExcelCellString(row.getCell(poCutCol).value));
          if (cVal) poSumCut += cVal;
        }
        if (poOutCol !== -1) {
          const oVal = parseNumericCell(extractExcelCellString(row.getCell(poOutCol).value));
          if (oVal) poSumOutput += oVal;
        }
        if (poPackCol !== -1) {
          const pVal = parseNumericCell(extractExcelCellString(row.getCell(poPackCol).value));
          if (pVal) poSumPack += pVal;
        }
      }

      if (dailyHeaderRow === -1) {
        const foundCutCol = isMetricOnlyRole
          ? -1
          : cellTexts.findIndex((t) =>
              /^(daily cutting|daily cut|cutting output|cutting qty|cut qty|total cut|ttl cut|cut till)$/.test(t)
            );
        const foundInputCol = isMetricOnlyRole
          ? -1
          : cellTexts.findIndex((t, idx) =>
              idx !== foundCutCol &&
              /^(cutting input|cut input|ttl input|total input|input qty|daily input)$/.test(t)
            );
        const foundPackCol = isOutputOnlyRole
          ? -1
          : cellTexts.findIndex(
              (t, idx) =>
                idx !== foundCutCol &&
                idx !== foundInputCol &&
                !/\b(bal|balance|remain|remaining|left|due|short|excess|rate|percent|pct|status|target|plan)\b/.test(
                  t
                ) &&
                /^(packing qty|packed qty|pack qty|packing output|pack output|ttl pack|total pack|packing till|pack till|packed till|pack finished|finished pack|packing|packed|pack|daily packing|today packing|daily pack|today pack)$/.test(
                  t
                )
            );
        const foundOutCol = isPackingOnlyRole
          ? -1
          : cellTexts.findIndex(
              (t, idx) =>
                idx !== foundCutCol &&
                idx !== foundInputCol &&
                idx !== foundPackCol &&
                !/\b(bal|balance|remain|remaining|left|due|short|excess|rate|percent|pct|status|target|plan|cut|cutting|pack|packing|packed)\b/.test(
                  t
                ) &&
                /^(output qty|sewing output|sew output|sewing qty|sew qty|line output|production output|prod output|ttl output|total output|output till|output|sewing|daily output|today output|daily sewing|today sewing)$/.test(
                  t
                )
            );
        const foundDateCol = cellTexts.findIndex(
          (t) => t === 'date' || t === 'date line' || t.startsWith('date ')
        );
        if ((foundCutCol !== -1 || foundOutCol !== -1 || foundPackCol !== -1) && (foundDateCol !== -1 || r > 15)) {
          dailyHeaderRow = r;
          cutColIdx = foundCutCol !== -1 ? foundCutCol + 1 : -1;
          dateColIdx = foundDateCol !== -1 ? foundDateCol + 1 : 1;
          dailyHeaderIsCumulative =
            foundCutCol !== -1 && /(ttl|total|till|cum)/.test(cellTexts[foundCutCol]);
          const foundTgtCol = cellTexts.findIndex((t) =>
            /^(daily target|per day target|target|target qty)$/.test(t)
          );
          if (foundTgtCol !== -1) dailyTargetColIdx = foundTgtCol + 1;

          if (foundInputCol !== -1) {
            cutInputColIdx = foundInputCol + 1;
            cutInputIsCumulative = /(ttl|total|till|cum)/.test(cellTexts[foundInputCol]);
          }

          if (foundOutCol !== -1) {
            outColIdx = foundOutCol + 1;
            outIsCumulative =
              /(ttl|total|till|cum|finished)/.test(cellTexts[foundOutCol]) &&
              !/(daily|today)/.test(cellTexts[foundOutCol]);
          }

          if (foundPackCol !== -1) {
            packColIdx = foundPackCol + 1;
            packIsCumulative =
              /(ttl|total|till|cum|finished|packed)/.test(cellTexts[foundPackCol]) &&
              !/(daily|today)/.test(cellTexts[foundPackCol]);
          }
        }
      }
    });

    const isPgTab =
      Boolean(pgFromMeta || pgFromTabName) &&
      (dailyHeaderRow !== -1 ||
        poHeaderRow !== -1 ||
        poTtlQty !== null ||
        dailyTargetFromMeta !== null ||
        outputFromMeta !== null ||
        packFromMeta !== null);

    if (isPgTab && (pgNumber || extraCodes.length > 0)) {
      handledSheetIds.add(ws.id);
      usedPgTabLayout = true;

      let maxDailyCutDate = '';
      let sumDailyCut = 0;
      let latestDailyCutOnMaxDate = 0;
      let sumDailyInput = 0;
      let latestInputOnMaxDate = 0;
      let maxInputDate = '';
      let hasInputData = false;
      let sumDailyOutput = 0;
      let latestOutputOnMaxDate = 0;
      let maxOutputDate = '';
      let hasOutputData = false;
      let sumDailyPack = 0;
      let latestPackOnMaxDate = 0;
      let maxPackDate = '';
      let hasPackData = false;
      let latestTargetFromRows: number | null = null;
      let latestTargetDate = '';

      if (dailyHeaderRow !== -1 && (cutColIdx !== -1 || outColIdx !== -1 || packColIdx !== -1)) {
        const nowProdIso = new Date().toISOString();
        const normTabLine = normalizeIdentifierString(lineFromMeta || '');
        const normTabStyle = normalizeIdentifierString(styleFromMeta || '');
        ws.eachRow({ includeEmpty: false }, (row, r) => {
          if (r <= dailyHeaderRow) return;
          const dateStr = extractExcelCellString(row.getCell(dateColIdx).value);
          if (isSummaryOrArtifactText(dateStr)) return;
          const dateIso = parseFlexibleSheetDate(dateStr, fallbackYear);
          if (!dateIso) return;

          if (!isMetricOnlyRole && dailyTargetColIdx !== -1) {
            const tRowVal = parseNumericCell(
              extractExcelCellString(row.getCell(dailyTargetColIdx).value)
            );
            if (tRowVal && dateIso >= latestTargetDate) {
              latestTargetFromRows = tRowVal;
              latestTargetDate = dateIso;
            }
          }

          if (!isMetricOnlyRole && cutInputColIdx !== -1) {
            const inVal = parseNumericCell(extractExcelCellString(row.getCell(cutInputColIdx).value));
            if (inVal !== null) {
              hasInputData = true;
              sumDailyInput += inVal;
              if (!maxInputDate || dateIso >= maxInputDate) {
                latestInputOnMaxDate =
                  dateIso > maxInputDate ? inVal : Math.max(latestInputOnMaxDate, inVal);
                maxInputDate = dateIso;
              }
            }
          }

          let rowOutStrict: number | null = null;
          if (!isPackingOnlyRole && outColIdx !== -1) {
            const outParsed = parseStrictNumericCell(extractExcelCellString(row.getCell(outColIdx).value));
            if (outParsed.invalid && allValidationIssues.length < 60) {
              allValidationIssues.push({
                id: `VAL-${ws.name}-O-${r}`,
                sheetLabel: ws.name,
                role: sheetRole,
                rowNumber: r,
                columnName: 'Output Qty',
                reason: 'invalid_number',
                message: `Invalid Output numeric value "${extractExcelCellString(row.getCell(outColIdx).value)}".`,
                rawSnippet: extractExcelCellString(row.getCell(outColIdx).value).slice(0, 60),
              });
            }
            if (outParsed.value !== null) {
              rowOutStrict = outParsed.value;
              hasOutputData = true;
              sumDailyOutput += outParsed.value;
              if (!maxOutputDate || dateIso >= maxOutputDate) {
                latestOutputOnMaxDate =
                  dateIso > maxOutputDate ? outParsed.value : Math.max(latestOutputOnMaxDate, outParsed.value);
                maxOutputDate = dateIso;
              }
            }
          }

          let rowPackStrict: number | null = null;
          if (!isOutputOnlyRole && packColIdx !== -1) {
            const pkParsed = parseStrictNumericCell(extractExcelCellString(row.getCell(packColIdx).value));
            if (pkParsed.invalid && allValidationIssues.length < 60) {
              allValidationIssues.push({
                id: `VAL-${ws.name}-P-${r}`,
                sheetLabel: ws.name,
                role: sheetRole,
                rowNumber: r,
                columnName: 'Packing Qty',
                reason: 'invalid_number',
                message: `Invalid Packing numeric value "${extractExcelCellString(row.getCell(packColIdx).value)}".`,
                rawSnippet: extractExcelCellString(row.getCell(packColIdx).value).slice(0, 60),
              });
            }
            if (pkParsed.value !== null) {
              rowPackStrict = pkParsed.value;
              hasPackData = true;
              sumDailyPack += pkParsed.value;
              if (!maxPackDate || dateIso >= maxPackDate) {
                latestPackOnMaxDate =
                  dateIso > maxPackDate ? pkParsed.value : Math.max(latestPackOnMaxDate, pkParsed.value);
                maxPackDate = dateIso;
              }
            }
          }

          let rowCutStrict: number | null = null;
          if (cutColIdx !== -1 && !isMetricOnlyRole) {
            const cutStr = extractExcelCellString(row.getCell(cutColIdx).value);
            const cutParsed = parseStrictNumericCell(cutStr);
            if (cutParsed.invalid && allValidationIssues.length < 60) {
              allValidationIssues.push({
                id: `VAL-${ws.name}-C-${r}`,
                sheetLabel: ws.name,
                role: sheetRole,
                rowNumber: r,
                columnName: 'Cutting Qty',
                reason: 'invalid_number',
                message: `Invalid Cutting numeric value "${cutStr}".`,
                rawSnippet: cutStr.slice(0, 60),
              });
            }
            if (cutParsed.value !== null) {
              rowCutStrict = cutParsed.value;
              if (cutParsed.value > 0) {
                sumDailyCut += cutParsed.value;
                if (!maxDailyCutDate || dateIso >= maxDailyCutDate) {
                  if (dateIso > maxDailyCutDate) {
                    latestDailyCutOnMaxDate = cutParsed.value;
                  } else {
                    latestDailyCutOnMaxDate = Math.max(latestDailyCutOnMaxDate, cutParsed.value);
                  }
                  maxDailyCutDate = dateIso;
                }
              }
            }
          }

          if (rowCutStrict !== null || rowOutStrict !== null || rowPackStrict !== null) {
            const rowKey = buildProductionRowKey(dateIso, normTabLine, normTabStyle, '');
            const baseProd = {
              key: rowKey,
              dateIso,
              factory: (inferredFactory ?? '') as FactoryName | '',
              line: normTabLine,
              style: normTabStyle,
              po: '',
              pgNumber: pgNumber ?? '',
              cuttingQty: rowCutStrict,
              outputQty: rowOutStrict,
              packingQty: rowPackStrict,
              updatedAtIso: nowProdIso,
            };
            allProductionRows.push({
              ...baseProd,
              rowHash: computeProductionRowHash(baseProd),
            });
          }
        });
      }

      const finalOrderQty = isMetricOnlyRole ? null : poTtlQty ?? (poSumQty > 0 ? poSumQty : null);
      const finalDailyTarget = isMetricOnlyRole ? null : latestTargetFromRows ?? dailyTargetFromMeta;
      const finalCuttingQty = isMetricOnlyRole
        ? 0
        : dailyHeaderIsCumulative
          ? Math.max(latestDailyCutOnMaxDate, poTtlCut ?? 0)
          : Math.max(poTtlCut ?? 0, sumDailyCut, daywiseTotalCut ?? 0, poSumCut);
      const finalInputQty =
        !isMetricOnlyRole && hasInputData
          ? cutInputIsCumulative
            ? latestInputOnMaxDate
            : sumDailyInput
          : null;
      const finalOutputQty = isPackingOnlyRole
        ? null
        : hasOutputData
          ? outIsCumulative
            ? Math.max(latestOutputOnMaxDate, poTtlOutput ?? 0)
            : Math.max(poTtlOutput ?? 0, sumDailyOutput, poSumOutput)
          : poTtlOutput ?? (poSumOutput > 0 ? poSumOutput : outputFromMeta);
      const finalPackQty = isOutputOnlyRole
        ? null
        : hasPackData
          ? packIsCumulative
            ? Math.max(latestPackOnMaxDate, poTtlPack ?? 0)
            : Math.max(poTtlPack ?? 0, sumDailyPack, poSumPack)
          : poTtlPack ?? (poSumPack > 0 ? poSumPack : packFromMeta);
      const latestDateIso = maxDailyCutDate || maxOutputDate || maxPackDate || topDateIso || referenceDateIso;

      if (
        finalCuttingQty === 0 &&
        finalOrderQty === null &&
        finalDailyTarget === null &&
        finalInputQty === null &&
        finalOutputQty === null &&
        finalPackQty === null
      ) {
        continue;
      }

      const allMatched = findAllMatchingRecordsForPg(
        records,
        inferredFactory,
        pgNumber,
        lineFromMeta,
        extraCodes,
        recordIndex
      );
      const primaryRecord =
        allMatched.find((rec) => rec.isManualRunning && rec.orderStatus !== 'Order Closed') ??
        allMatched.find((rec) => rec.orderStatus !== 'Order Closed') ??
        allMatched[0] ??
        null;

      if (!primaryRecord) {
        unmatchedCount += 1;
        if (sampleUnmatched.length < 6) {
          sampleUnmatched.push(
            `${inferredFactory ?? 'Any Factory'} · ${pgNumber || extraCodes[0] || ws.name}${lineFromMeta ? ` (Line ${lineFromMeta})` : ''}`
          );
        }
        continue;
      }

      handledPgRecords.add(primaryRecord.id);
      matchedRows += 1;

      if (
        finalOrderQty !== null ||
        finalDailyTarget !== null ||
        finalInputQty !== null ||
        finalOutputQty !== null ||
        finalPackQty !== null ||
        (!isMetricOnlyRole && (remarkFromMeta.length > 0 || releasedFromMeta))
      ) {
        const allPgMatched = findAllRecordsForPgAcrossLines(
          records,
          inferredFactory,
          pgNumber,
          extraCodes,
          recordIndex
        );
        const targetRecs = allPgMatched.length > 0 ? allPgMatched : allMatched;
        const existingPatch = recordPatchMap.get(primaryRecord.id);
        if (existingPatch) {
          for (const rec of targetRecs) existingPatch.recordIds.add(rec.id);
          if (finalOrderQty !== null) existingPatch.plannedQty = finalOrderQty;
          if (finalDailyTarget !== null) existingPatch.dailyTargetQty = finalDailyTarget;
          if (finalInputQty !== null) existingPatch.cuttingInputQty = finalInputQty;
          if (finalOutputQty !== null) existingPatch.outputQty = finalOutputQty;
          if (finalPackQty !== null) existingPatch.packingQty = finalPackQty;
          if (!isMetricOnlyRole && remarkFromMeta) existingPatch.remarks.add(remarkFromMeta);
          if (!isMetricOnlyRole && releasedFromMeta) existingPatch.foFullQtyReleased = true;
        } else {
          recordPatchMap.set(primaryRecord.id, {
            primaryRecordId: primaryRecord.id,
            recordIds: new Set(targetRecs.map((rec) => rec.id)),
            plannedQty: finalOrderQty,
            dailyTargetQty: finalDailyTarget,
            cuttingInputQty: finalInputQty,
            outputQty: finalOutputQty,
            packingQty: finalPackQty,
            remarks: !isMetricOnlyRole && remarkFromMeta ? new Set([remarkFromMeta]) : new Set(),
            foFullQtyReleased: !isMetricOnlyRole && releasedFromMeta,
          });
        }
      }

      if (!isMetricOnlyRole && finalCuttingQty > 0) {
        const existingEntry = latestEntryByRecord.get(primaryRecord.id);
        const tabNote = `${ws.name}${lineFromMeta ? ` (Line ${lineFromMeta})` : ''}`;
        if (!existingEntry || latestDateIso > existingEntry.dateIso) {
          latestEntryByRecord.set(primaryRecord.id, {
            record: primaryRecord,
            dateIso: latestDateIso,
            qty: finalCuttingQty,
            remarks: new Set([tabNote]),
          });
        } else if (latestDateIso === existingEntry.dateIso) {
          existingEntry.qty = Math.max(existingEntry.qty, finalCuttingQty);
          existingEntry.remarks.add(tabNote);
        }
      }
    }
  }

  // PASS 2: Standard tabular / Summary / Output / Packing / date-matrix sheets
  let fallbackLayout: ParsedSheetResult['detectedLayout'] = 'daily_rows';
  for (const ws of wb.worksheets) {
    if (handledSheetIds.has(ws.id)) continue;
    const wsNameUpper = ws.name.toUpperCase();
    if (wsNameUpper === 'NOTE' || wsNameUpper === 'NOTES') continue;
    // When PG tabs were already parsed, also scan Summary / Output / Packing / Finishing tabs
    const isSummaryFallback = usedPgTabLayout;
    const isExplicitPackingTab = /PACK|FINISH/.test(wsNameUpper);
    const isExplicitOutputTab = !isExplicitPackingTab && /\bOUTPUT\b|SEWING|PRODUCTION/.test(wsNameUpper);
    if (isSummaryFallback && !/SUMMARY|STATUS|REPORT|PACK|FINISH|OUTPUT|SEWING|DAILY|MASTER/.test(wsNameUpper)) {
      continue;
    }

    const matrixRows = worksheetToStringMatrix(ws);
    if (matrixRows.length < 2) continue;

    try {
      const parsed = parseSheetRowsMatrix({
        rows: matrixRows,
        records,
        referenceDateIso,
        syncMode,
        defaultFactory: inferredFactory,
        sheetLabel: ws.name,
        sheetRole: isOutputOnlyRole || isExplicitOutputTab
          ? 'output'
          : isPackingOnlyRole || isExplicitPackingTab
            ? 'packing'
            : 'cutting',
        recordIndex,
      });
      fallbackLayout = parsed.detectedLayout;

      for (const upd of parsed.recordUpdates) {
        const primaryId = upd.primaryRecordId || upd.recordIds[0];
        if (!primaryId) continue;
        // Always merge Summary/Output/Packing/Status updates even for PGs handled in PASS 1
        const existingPatch = recordPatchMap.get(primaryId);
        if (existingPatch) {
          for (const rid of upd.recordIds) existingPatch.recordIds.add(rid);
          if (existingPatch.plannedQty === null && upd.plannedQty !== undefined && upd.plannedQty !== null) {
            existingPatch.plannedQty = upd.plannedQty;
          }
          if (
            existingPatch.dailyTargetQty === null &&
            upd.dailyTargetQty !== undefined &&
            upd.dailyTargetQty !== null
          ) {
            existingPatch.dailyTargetQty = upd.dailyTargetQty;
          }
          if (
            existingPatch.cuttingInputQty === null &&
            upd.cuttingInputQty !== undefined &&
            upd.cuttingInputQty !== null
          ) {
            existingPatch.cuttingInputQty = upd.cuttingInputQty;
          }
          if (
            upd.outputQty !== undefined &&
            upd.outputQty !== null &&
            (existingPatch.outputQty === null || isExplicitOutputTab || isOutputOnlyRole)
          ) {
            existingPatch.outputQty = upd.outputQty;
          }
          if (
            upd.packingQty !== undefined &&
            upd.packingQty !== null &&
            (existingPatch.packingQty === null || isExplicitPackingTab || isPackingOnlyRole)
          ) {
            existingPatch.packingQty = upd.packingQty;
          }
          if (upd.sheetRemark) {
            existingPatch.remarks.add(upd.sheetRemark);
          }
          if (upd.foFullQtyReleased) {
            existingPatch.foFullQtyReleased = true;
          }
        } else {
          recordPatchMap.set(primaryId, {
            primaryRecordId: primaryId,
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

      if (!isSummaryFallback || isExplicitPackingTab || isExplicitOutputTab) {
        matchedRows += parsed.matchedRows;
        unmatchedCount += parsed.unmatchedCount;
        for (const s of parsed.sampleUnmatched) {
          if (sampleUnmatched.length < 6 && !sampleUnmatched.includes(s)) {
            sampleUnmatched.push(s);
          }
        }
      }

      for (const prow of parsed.productionRows) {
        allProductionRows.push(prow);
      }
      for (const uh of parsed.unmappedHeaders) {
        if (!allUnmappedHeaders.includes(uh)) allUnmappedHeaders.push(uh);
      }
      for (const vi of parsed.validationIssues) {
        if (allValidationIssues.length < 80) allValidationIssues.push(vi);
      }

      for (const entry of parsed.entries) {
        if (isSummaryFallback && handledPgRecords.has(entry.recordId)) continue;
        const matchedRecord = recordIndex.byId.get(entry.recordId);
        if (!matchedRecord) continue;
        const existing = latestEntryByRecord.get(entry.recordId);
        if (!existing || entry.dateIso > existing.dateIso) {
          latestEntryByRecord.set(entry.recordId, {
            record: matchedRecord,
            dateIso: entry.dateIso,
            qty: entry.cuttingQty,
            remarks: new Set([ws.name]),
          });
        } else if (entry.dateIso === existing.dateIso) {
          existing.qty = Math.max(existing.qty, entry.cuttingQty);
          existing.remarks.add(ws.name);
        }
      }
    } catch {
      // Skip unrelated sheets like empty Sheet1 or Note sheets
    }
  }

  const entries: DailyCuttingEntry[] = [];
  let totalQty = 0;

  for (const item of latestEntryByRecord.values()) {
    totalQty += item.qty;
    const note = Array.from(item.remarks).join(' · ');
    entries.push({
      id: `SHEET-${item.record.id}-${item.dateIso}`,
      dateIso: item.dateIso,
      recordId: item.record.id,
      factory: item.record.factory,
      line: item.record.line,
      pgNumber: item.record.pgNumber,
      style: item.record.style,
      cuttingQty: item.qty,
      remarks: note ? `Latest Total Cut (${item.dateIso}) · ${note}` : `Latest Total Cut (${item.dateIso})`,
      source: 'sheet',
    });
  }

  entries.sort((a, b) => b.dateIso.localeCompare(a.dateIso));

  const recordUpdates: RecordSheetPatch[] = Array.from(recordPatchMap.values()).map((p) => {
    const joinedRemark = Array.from(p.remarks).join(' · ').trim();
    return {
      primaryRecordId: p.primaryRecordId,
      recordIds: Array.from(p.recordIds),
      plannedQty: p.plannedQty,
      dailyTargetQty: p.dailyTargetQty,
      cuttingInputQty: p.cuttingInputQty,
      outputQty: p.outputQty,
      packingQty: p.packingQty,
      sheetRemark: joinedRemark || undefined,
      foFullQtyReleased: p.foFullQtyReleased,
    };
  });

  return {
    entries,
    recordUpdates,
    productionRows: mergeProductionRowsList(allProductionRows, false),
    validationIssues: allValidationIssues,
    unmappedHeaders: allUnmappedHeaders,
    matchedRows,
    unmatchedCount,
    sampleUnmatched,
    totalQty,
    detectedLayout: usedPgTabLayout ? 'pg_tabs_xlsx' : fallbackLayout,
  };
}

export async function convertMasterPlanXlsxToCsv(buffer: Buffer, maxUploadBytes = DEFAULT_MAX_UPLOAD_BYTES): Promise<string> {
  if (!buffer || buffer.length === 0) {
    throw new Error('Uploaded Excel file is empty.');
  }
  if (buffer.length > maxUploadBytes) {
    throw new Error('Uploaded Excel file exceeds the 15 MB limit.');
  }
  const isZip =
    buffer.length >= 4 &&
    buffer[0] === 0x50 &&
    buffer[1] === 0x4b &&
    (buffer[2] === 0x03 || buffer[2] === 0x05 || buffer[2] === 0x07);
  if (!isZip) {
    throw new Error('Invalid .xlsx file signature.');
  }

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer as unknown as Parameters<typeof wb.xlsx.load>[0]);
  const ws =
    wb.worksheets.find((sheet) => {
      const upper = sheet.name.toUpperCase();
      return upper.includes('PLAN') || upper.includes('MASTER') || upper.includes('CLUSTER');
    }) ?? wb.worksheets[0];
  if (!ws) {
    throw new Error('The uploaded .xlsx file does not contain any worksheets.');
  }

  const rows = worksheetToStringMatrix(ws, 60);
  return rows
    .map((cells) =>
      cells
        .map((cell) => {
          if (cell.includes(',') || cell.includes('"') || cell.includes('\n')) {
            return `"${cell.replace(/"/g, '""')}"`;
          }
          return cell;
        })
        .join(',')
    )
    .join('\n');
}

export interface FetchedSheetPayload {
  kind: 'xlsx' | 'csv';
  buffer: Buffer;
  text: string;
}

export interface CuttingSheetSourceDescriptor {
  sourceKey: string;
  label: string;
  url: string;
  defaultFactory?: FactoryName;
  sheetRole: SheetSyncRole;
}

export function collectConfiguredSheetSources(
  cfg: CuttingSheetSyncConfig
): CuttingSheetSourceDescriptor[] {
  const primaryUrl = (cfg.sheetUrl || '').trim();
  const factoryUrlEntries = ALLOWED_FACTORIES.map((fac) => ({
    factory: fac,
    url: (cfg.factoryUrls?.[fac] || '').trim(),
  })).filter((x) => Boolean(x.url));
  const outputPrimaryUrl = (cfg.outputSheetUrl || '').trim();
  const outputFactoryUrlEntries = ALLOWED_FACTORIES.map((fac) => ({
    factory: fac,
    url: (cfg.outputFactoryUrls?.[fac] || '').trim(),
  })).filter((x) => Boolean(x.url));
  const packingPrimaryUrl = (cfg.packingSheetUrl || '').trim();
  const packingFactoryUrlEntries = ALLOWED_FACTORIES.map((fac) => ({
    factory: fac,
    url: (cfg.packingFactoryUrls?.[fac] || '').trim(),
  })).filter((x) => Boolean(x.url));

  const sources: CuttingSheetSourceDescriptor[] = [];

  for (const item of factoryUrlEntries) {
    sources.push({
      sourceKey: `cutting:${item.factory}`,
      label: item.factory,
      url: item.url,
      defaultFactory: item.factory,
      sheetRole: 'cutting',
    });
  }
  if (primaryUrl && !factoryUrlEntries.some((x) => x.url === primaryUrl)) {
    sources.push({
      sourceKey: 'cutting:combined',
      label: 'Main Sheet',
      url: primaryUrl,
      sheetRole: 'cutting',
    });
  }
  for (const item of outputFactoryUrlEntries) {
    sources.push({
      sourceKey: `output:${item.factory}`,
      label: `${item.factory} Output`,
      url: item.url,
      defaultFactory: item.factory,
      sheetRole: 'output',
    });
  }
  if (
    outputPrimaryUrl &&
    !outputFactoryUrlEntries.some((x) => x.url === outputPrimaryUrl)
  ) {
    sources.push({
      sourceKey: 'output:combined',
      label: 'Main Output Sheet',
      url: outputPrimaryUrl,
      sheetRole: 'output',
    });
  }
  for (const item of packingFactoryUrlEntries) {
    sources.push({
      sourceKey: `packing:${item.factory}`,
      label: `${item.factory} Packing`,
      url: item.url,
      defaultFactory: item.factory,
      sheetRole: 'packing',
    });
  }
  if (
    packingPrimaryUrl &&
    !packingFactoryUrlEntries.some((x) => x.url === packingPrimaryUrl)
  ) {
    sources.push({
      sourceKey: 'packing:combined',
      label: 'Main Packing Sheet',
      url: packingPrimaryUrl,
      sheetRole: 'packing',
    });
  }

  return sources;
}

/**
 * Quote-aware O(N) CSV/TSV line boundary slicer for bounded Cloudflare Worker batches.
 * Scans char codes directly without allocating cell strings across the entire file.
 */
export function splitCsvRawRecordSlices(
  rawText: string,
  maxDataRows = 120
): {
  headerPrefix: string;
  chunks: string[];
  totalDataRows: number;
} {
  const clean = rawText.replace(/^\uFEFF/, '');
  const lineRanges: Array<[number, number]> = [];
  let start = 0;
  let inQuotes = false;
  const len = clean.length;

  for (let i = 0; i < len; i++) {
    const ch = clean.charCodeAt(i);
    if (ch === 34 /* " */) {
      if (inQuotes && i + 1 < len && clean.charCodeAt(i + 1) === 34) {
        i += 1; // skip escaped quote ""
      } else {
        inQuotes = !inQuotes;
      }
    } else if (!inQuotes && (ch === 10 /* \n */ || ch === 13 /* \r */)) {
      if (i > start) {
        lineRanges.push([start, i]);
      }
      if (ch === 13 && i + 1 < len && clean.charCodeAt(i + 1) === 10) {
        i += 1;
      }
      start = i + 1;
    }
  }
  if (start < len) {
    lineRanges.push([start, len]);
  }

  // Filter out purely whitespace lines using fast substring trim check
  const nonEmptyRanges: Array<[number, number]> = [];
  for (const [s, e] of lineRanges) {
    let hasNonSpace = false;
    for (let j = s; j < e; j++) {
      const code = clean.charCodeAt(j);
      if (code !== 32 && code !== 9 && code !== 13 && code !== 10) {
        hasNonSpace = true;
        break;
      }
    }
    if (hasNonSpace) nonEmptyRanges.push([s, e]);
  }

  if (nonEmptyRanges.length < 2) {
    return { headerPrefix: '', chunks: [], totalDataRows: 0 };
  }

  // Detect header row among first 15 non-empty lines identically to parseSheetRowsMatrix
  const probeLimit = Math.min(15, nonEmptyRanges.length);
  const probeLines: string[] = [];
  for (let i = 0; i < probeLimit; i++) {
    probeLines.push(clean.slice(nonEmptyRanges[i][0], nonEmptyRanges[i][1]));
  }
  const probeText = probeLines.join('\n');
  const probeRows = splitSheetTextRows(probeText);
  let headerIdx = -1;
  for (let i = 0; i < probeRows.length; i++) {
    const joined = probeRows[i].map(normalizeHeader).join(' | ');
    const hasPgHeader = /\bpg\b|pg#|pg no|pg number|\bp\s*g\b/.test(joined);
    const hasPoOrStyleOrLine =
      /\bpo\b|po no|po#|po number|purchase order|\bstyle\b|\bline\b|\bfloor\b|\bdate\b/.test(joined);
    const hasProdCol =
      /cut|pack|packed|packing|output|sew|sewing|prod|production|finish|carton|ctn|poly|qty|pcs|total|ttl|factory|unit|date|line|floor|target|fo/.test(
        joined
      ) || probeRows[i].some((c) => parseFlexibleSheetDate(c, new Date().getFullYear()) !== null);
    if (
      (hasPgHeader && hasProdCol) ||
      (hasPoOrStyleOrLine && /\b(cut|cutting|output|sew|sewing|pack|packed|packing)\b/.test(joined))
    ) {
      headerIdx = i;
      break;
    }
  }
  if (headerIdx === -1) headerIdx = 0;

  // Include optional title row (line 0 if headerIdx > 0 for factory detection) + exact header row
  const headerLines: string[] = [];
  if (headerIdx > 0) {
    headerLines.push(clean.slice(nonEmptyRanges[0][0], nonEmptyRanges[0][1]));
  }
  headerLines.push(clean.slice(nonEmptyRanges[headerIdx][0], nonEmptyRanges[headerIdx][1]));
  const headerPrefix = headerLines.join('\n');

  const dataRanges = nonEmptyRanges.slice(headerIdx + 1);
  if (dataRanges.length === 0) {
    return { headerPrefix, chunks: [], totalDataRows: 0 };
  }

  const safeBatch = Math.max(25, Math.min(500, maxDataRows));
  const chunks: string[] = [];
  for (let i = 0; i < dataRanges.length; i += safeBatch) {
    const sliceEndIdx = Math.min(dataRanges.length - 1, i + safeBatch - 1);
    const chunkBody = clean.slice(dataRanges[i][0], dataRanges[sliceEndIdx][1]);
    chunks.push(`${headerPrefix}\n${chunkBody}`);
  }

  return {
    headerPrefix,
    chunks,
    totalDataRows: dataRanges.length,
  };
}

function extractSheetJsCellString(rawValue: unknown): string {
  if (rawValue === null || rawValue === undefined) return '';
  if (rawValue instanceof Date) {
    const iso = toIsoDate(
      rawValue.getUTCFullYear(),
      rawValue.getUTCMonth(),
      rawValue.getUTCDate()
    );
    return iso ?? '';
  }
  if (typeof rawValue === 'number') {
    return Number.isFinite(rawValue) ? String(rawValue) : '';
  }
  if (typeof rawValue === 'boolean') {
    return rawValue ? 'TRUE' : 'FALSE';
  }
  return String(rawValue).trim();
}

export function parseXlsxSheetNamesLightweight(buffer: Uint8Array): string[] {
  if (!buffer || buffer.length < 32) {
    throw new Error('Excel workbook payload is empty or truncated.');
  }
  const startsWithPk = buffer[0] === 0x50 && buffer[1] === 0x4b;
  const isValidZipPk =
    startsWithPk &&
    ((buffer[2] === 0x03 && buffer[3] === 0x04) || (buffer[2] === 0x05 && buffer[3] === 0x06));
  if (startsWithPk && !isValidZipPk) {
    throw new Error('Corrupt or invalid XLSX ZIP workbook header.');
  }
  const wb = XLSX.read(buffer, { type: 'array', bookSheets: true });
  const names = (wb.SheetNames || []).filter((name) => {
    const upper = name.trim().toUpperCase();
    return upper !== 'NOTE' && upper !== 'NOTES';
  });
  if (names.length === 0) {
    throw new Error('Excel workbook contains no readable worksheets.');
  }
  return names;
}

export function parseXlsxSingleSheetSubset(params: {
  buffer: Uint8Array;
  sheetNames: string[];
  records: SyncRecordCompact[];
  referenceDateIso: string;
  syncMode: CuttingSheetSyncMode;
  defaultFactory?: FactoryName | null;
  sourceLabel?: string;
  sheetRole?: SheetSyncRole;
  recordIndex?: RecordLookupIndex;
}): ParsedSheetResult {
  const recordIndex = params.recordIndex ?? buildRecordLookupIndex(params.records);
  const sheetRole = params.sheetRole ?? 'cutting';
  const wb = XLSX.read(params.buffer, {
    type: 'array',
    sheets: params.sheetNames,
    cellDates: true,
    cellStyles: false,
    cellFormula: false,
    cellHTML: false,
    cellNF: false,
    dense: true,
  });

  const deltas: Array<{
    parsed: ParsedSheetResult;
    sheetName: string;
  }> = [];

  let inferredFactory: FactoryName | null = params.defaultFactory ?? null;
  if (!inferredFactory && params.sourceLabel) {
    inferredFactory = detectFactoryHintFromText(params.sourceLabel);
  }

  for (const name of params.sheetNames) {
    const ws = wb.Sheets?.[name];
    if (!ws) continue;
    const rawAoa = XLSX.utils.sheet_to_json<unknown[]>(ws, {
      header: 1,
      raw: true,
      defval: '',
    });
    const matrix: string[][] = [];
    for (const row of rawAoa) {
      if (!Array.isArray(row)) continue;
      const cells: string[] = [];
      let hasVal = false;
      const maxC = Math.min(row.length, 45);
      for (let c = 0; c < maxC; c++) {
        const s = extractSheetJsCellString(row[c]);
        if (s) hasVal = true;
        cells.push(s);
      }
      if (hasVal) matrix.push(cells);
    }
    if (matrix.length < 2) continue;

    const upperName = name.toUpperCase();
    const isExplicitPackingTab = /PACK|FINISH/.test(upperName);
    const isExplicitOutputTab = !isExplicitPackingTab && /\bOUTPUT\b|SEWING|PRODUCTION/.test(upperName);
    const tabFactory = inferredFactory ?? detectFactoryHintFromText(name);
    const effectiveRole: SheetSyncRole =
      sheetRole === 'output' || isExplicitOutputTab
        ? 'output'
        : sheetRole === 'packing' || isExplicitPackingTab
          ? 'packing'
          : 'cutting';

    // Check for individual PG# tab metadata block (rows 1..10 key/value + daily cutting/output/packing table)
    const fallbackYear = Number(params.referenceDateIso.slice(0, 4)) || new Date().getFullYear();
    let pgFromMeta: string | null = null;
    let lineFromMeta: string | null = null;
    let styleFromMeta = '';
    let dailyTargetFromMeta: number | null = null;
    let outputFromMeta: number | null = null;
    let packFromMeta: number | null = null;
    let remarkFromMeta = '';
    let releasedFromMeta = false;
    let topDateIso: string | null = null;

    for (let r = 0; r < Math.min(10, matrix.length); r++) {
      const row = matrix[r];
      const k = (row[0] || '').trim().toLowerCase();
      const v = (row[1] || '').trim();
      if (k === 'pg' || k === 'pg#' || k === 'pg no') pgFromMeta = normalizePgValue(v);
      else if (k === 'line' || k === 'line no') lineFromMeta = v;
      else if (k === 'des' || k === 'style') styleFromMeta = v;
      else if (/per\s*day\s*target|daily\s*target|target\s*\/?\s*day/.test(k)) {
        const tv = parseNumericCell(v);
        if (tv) dailyTargetFromMeta = tv;
      } else if (/^(output|output\s*qty|sewing\s*output|sew\s*output|ttl\s*output|total\s*output)$/.test(k)) {
        const ov = parseNumericCell(v);
        if (ov) outputFromMeta = ov;
      } else if (/^(packing|packed|packing\s*qty|packed\s*qty|ttl\s*pack|total\s*pack)$/.test(k)) {
        const pv = parseNumericCell(v);
        if (pv) packFromMeta = pv;
      } else if (/remark|fo\s*status|release\s*status|summary/.test(k) && v) {
        remarkFromMeta = remarkFromMeta ? `${remarkFromMeta} · ${v}` : v;
        if (detectFullQtyReleasedFromText(v)) releasedFromMeta = true;
      }
      if (!topDateIso && r < 4) {
        for (let c = 0; c < Math.min(row.length - 1, 14); c++) {
          const lbl = (row[c] || '').trim().toLowerCase();
          if (lbl === 'date' || lbl === 'update date') {
            const dIso = parseFlexibleSheetDate(row[c + 1] || '', fallbackYear);
            if (dIso) {
              topDateIso = dIso;
              break;
            }
          }
        }
      }
    }

    const pgTabNumber = pgFromMeta ?? normalizePgValue(name);
    if (pgTabNumber && (pgFromMeta || dailyTargetFromMeta !== null || outputFromMeta !== null || packFromMeta !== null)) {
      const extraCodes = extractExtraStyleCodeTokens(`${name} ${styleFromMeta}`);
      const allMatched = findAllMatchingRecordsForPg(
        params.records,
        tabFactory,
        pgTabNumber,
        lineFromMeta,
        extraCodes,
        recordIndex
      );
      const primaryRecord =
        allMatched.find((rec) => rec.isManualRunning && rec.orderStatus !== 'Order Closed') ??
        allMatched.find((rec) => rec.orderStatus !== 'Order Closed') ??
        allMatched[0] ??
        null;

      if (primaryRecord) {
        // Check for a daily table inside the PG tab so daily cutting/output/packing rows flow through parseSheetRowsMatrix
        const enrichedRows = matrix.map((r, idx) => {
          if (idx === 0) return r;
          return r;
        });
        let tabDelta: ParsedSheetResult | null = null;
        try {
          // Inject PG# + Line columns into tabular sub-table if found so parseSheetRowsMatrix matches every row
          const subParsed = parseSheetRowsMatrix({
            rows: enrichedRows.map((r) => [pgTabNumber, lineFromMeta || '', styleFromMeta || '', ...r]),
            records: params.records,
            referenceDateIso: params.referenceDateIso,
            syncMode: params.syncMode,
            defaultFactory: tabFactory,
            sheetLabel: name,
            sheetRole: effectiveRole,
            recordIndex,
          });
          tabDelta = subParsed;
        } catch {
          tabDelta = null;
        }
        const buckets = tabDelta?.dateBuckets ? [...tabDelta.dateBuckets] : [];
        if (buckets.length === 0 && (dailyTargetFromMeta || outputFromMeta || packFromMeta || remarkFromMeta || releasedFromMeta)) {
          const allPgRecs = findAllRecordsForPgAcrossLines(
            params.records,
            tabFactory,
            pgTabNumber,
            extraCodes,
            recordIndex
          );
          buckets.push({
            primaryRecordId: primaryRecord.id,
            factory: primaryRecord.factory,
            line: primaryRecord.line,
            pgNumber: primaryRecord.pgNumber,
            style: primaryRecord.style,
            allRecordIds: (allPgRecs.length > 0 ? allPgRecs : allMatched).map((x) => x.id),
            cuttingByDate: [],
            cuttingCumulative: false,
            inputByDate: [],
            inputCumulative: false,
            outputByDate: outputFromMeta ? [[topDateIso || params.referenceDateIso, outputFromMeta]] : [],
            outputCumulative: true,
            packingByDate: packFromMeta ? [[topDateIso || params.referenceDateIso, packFromMeta]] : [],
            packingCumulative: true,
            orderQty: null,
            orderQtyDateIso: '',
            dailyTargetQty: dailyTargetFromMeta,
            dailyTargetDateIso: topDateIso || params.referenceDateIso,
            remarks: remarkFromMeta ? [remarkFromMeta] : [],
            foFullQtyReleased: releasedFromMeta,
          });
        }
        deltas.push({
          sheetName: name,
          parsed: {
            entries: tabDelta?.entries ?? [],
            recordUpdates: tabDelta?.recordUpdates ?? [],
            productionRows: tabDelta?.productionRows ?? [],
            validationIssues: tabDelta?.validationIssues ?? [],
            unmappedHeaders: tabDelta?.unmappedHeaders ?? [],
            matchedRows: Math.max(tabDelta?.matchedRows ?? 0, 1),
            unmatchedCount: tabDelta?.unmatchedCount ?? 0,
            sampleUnmatched: tabDelta?.sampleUnmatched ?? [],
            totalQty: tabDelta?.totalQty ?? 0,
            detectedLayout: 'pg_tabs_xlsx',
            dateBuckets: buckets,
          },
        });
        continue;
      }
    }

    try {
      const parsed = parseSheetRowsMatrix({
        rows: matrix,
        records: params.records,
        referenceDateIso: params.referenceDateIso,
        syncMode: params.syncMode,
        defaultFactory: tabFactory,
        sheetLabel: name,
        sheetRole: effectiveRole,
        recordIndex,
      });
      deltas.push({ parsed, sheetName: name });
    } catch {
      // Skip non-production helper tabs cleanly
    }
  }

  return aggregateChunkDeltasToParsedResult(
    deltas.map((d) => ({
      dateBuckets: d.parsed.dateBuckets ?? [],
      productionRows: d.parsed.productionRows,
      validationIssues: d.parsed.validationIssues,
      unmappedHeaders: d.parsed.unmappedHeaders,
      matchedRows: d.parsed.matchedRows,
      unmatchedCount: d.parsed.unmatchedCount,
      sampleUnmatched: d.parsed.sampleUnmatched,
      detectedLayout: d.parsed.detectedLayout,
      sheetRole,
    })),
    { referenceDateIso: params.referenceDateIso }
  );
}

export interface ChunkedSheetDelta {
  dateBuckets: SheetDateBucketDelta[];
  productionRows: NormalizedProductionRow[];
  validationIssues: SheetValidationIssue[];
  unmappedHeaders: string[];
  matchedRows: number;
  unmatchedCount: number;
  sampleUnmatched: string[];
  detectedLayout?: ParsedSheetResult['detectedLayout'];
  sheetRole?: SheetSyncRole;
}

export function aggregateChunkDeltasToParsedResult(
  chunks: ChunkedSheetDelta[],
  options: { referenceDateIso: string }
): ParsedSheetResult {
  interface AggBucket {
    primaryRecordId: string;
    factory: FactoryName;
    line: string;
    pgNumber: string;
    style: string;
    allRecordIds: Set<string>;
    cuttingByDate: Map<string, number>;
    cuttingCumulative: boolean;
    inputByDate: Map<string, number>;
    inputCumulative: boolean;
    outputByDate: Map<string, number>;
    outputCumulative: boolean;
    packingByDate: Map<string, number>;
    packingCumulative: boolean;
    orderQty: number | null;
    orderQtyDateIso: string;
    dailyTargetQty: number | null;
    dailyTargetDateIso: string;
    remarks: Set<string>;
    foFullQtyReleased: boolean;
  }

  const byPrimaryId = new Map<string, AggBucket>();
  const allProdRows: NormalizedProductionRow[] = [];
  const allIssues: SheetValidationIssue[] = [];
  const allUnmapped: string[] = [];
  const sampleUnmatched: string[] = [];
  let matchedRows = 0;
  let unmatchedCount = 0;
  let detectedLayout: ParsedSheetResult['detectedLayout'] = 'daily_rows';

  for (const chunk of chunks) {
    matchedRows += chunk.matchedRows || 0;
    unmatchedCount += chunk.unmatchedCount || 0;
    if (chunk.detectedLayout) detectedLayout = chunk.detectedLayout;
    for (const s of chunk.sampleUnmatched || []) {
      if (sampleUnmatched.length < 6 && !sampleUnmatched.includes(s)) {
        sampleUnmatched.push(s);
      }
    }
    for (const uh of chunk.unmappedHeaders || []) {
      if (!allUnmapped.includes(uh)) allUnmapped.push(uh);
    }
    for (const vi of chunk.validationIssues || []) {
      if (allIssues.length < 100) allIssues.push(vi);
    }
    for (const prow of chunk.productionRows || []) {
      allProdRows.push(prow);
    }

    for (const b of chunk.dateBuckets || []) {
      let cur = byPrimaryId.get(b.primaryRecordId);
      if (!cur) {
        cur = {
          primaryRecordId: b.primaryRecordId,
          factory: b.factory,
          line: b.line,
          pgNumber: b.pgNumber,
          style: b.style,
          allRecordIds: new Set(b.allRecordIds),
          cuttingByDate: new Map(),
          cuttingCumulative: b.cuttingCumulative,
          inputByDate: new Map(),
          inputCumulative: b.inputCumulative,
          outputByDate: new Map(),
          outputCumulative: b.outputCumulative,
          packingByDate: new Map(),
          packingCumulative: b.packingCumulative,
          orderQty: null,
          orderQtyDateIso: '',
          dailyTargetQty: null,
          dailyTargetDateIso: '',
          remarks: new Set(),
          foFullQtyReleased: false,
        };
        byPrimaryId.set(b.primaryRecordId, cur);
      } else {
        for (const rid of b.allRecordIds) cur.allRecordIds.add(rid);
        if (b.cuttingCumulative) cur.cuttingCumulative = true;
        if (b.inputCumulative) cur.inputCumulative = true;
        if (b.outputCumulative) cur.outputCumulative = true;
        if (b.packingCumulative) cur.packingCumulative = true;
      }

      for (const [dt, q] of b.cuttingByDate) {
        const prev = cur.cuttingByDate.get(dt) ?? 0;
        cur.cuttingByDate.set(dt, cur.cuttingCumulative ? Math.max(prev, q) : prev + q);
      }
      for (const [dt, q] of b.inputByDate) {
        const prev = cur.inputByDate.get(dt) ?? 0;
        cur.inputByDate.set(dt, cur.inputCumulative ? Math.max(prev, q) : prev + q);
      }
      for (const [dt, q] of b.outputByDate) {
        const prev = cur.outputByDate.get(dt) ?? 0;
        cur.outputByDate.set(dt, cur.outputCumulative ? Math.max(prev, q) : prev + q);
      }
      for (const [dt, q] of b.packingByDate) {
        const prev = cur.packingByDate.get(dt) ?? 0;
        cur.packingByDate.set(dt, cur.packingCumulative ? Math.max(prev, q) : prev + q);
      }
      if (b.orderQty !== null && b.orderQty > 0 && b.orderQtyDateIso >= cur.orderQtyDateIso) {
        cur.orderQty = b.orderQty;
        cur.orderQtyDateIso = b.orderQtyDateIso;
      }
      if (b.dailyTargetQty !== null && b.dailyTargetQty > 0 && b.dailyTargetDateIso >= cur.dailyTargetDateIso) {
        cur.dailyTargetQty = b.dailyTargetQty;
        cur.dailyTargetDateIso = b.dailyTargetDateIso;
      }
      for (const rem of b.remarks) {
        if (rem) cur.remarks.add(rem);
      }
      if (b.foFullQtyReleased) cur.foFullQtyReleased = true;
    }
  }

  const entries: DailyCuttingEntry[] = [];
  const recordUpdates: RecordSheetPatch[] = [];
  const dateBuckets: SheetDateBucketDelta[] = [];
  let totalQty = 0;

  for (const cur of byPrimaryId.values()) {
    dateBuckets.push({
      primaryRecordId: cur.primaryRecordId,
      factory: cur.factory,
      line: cur.line,
      pgNumber: cur.pgNumber,
      style: cur.style,
      allRecordIds: Array.from(cur.allRecordIds),
      cuttingByDate: Array.from(cur.cuttingByDate.entries()),
      cuttingCumulative: cur.cuttingCumulative,
      inputByDate: Array.from(cur.inputByDate.entries()),
      inputCumulative: cur.inputCumulative,
      outputByDate: Array.from(cur.outputByDate.entries()),
      outputCumulative: cur.outputCumulative,
      packingByDate: Array.from(cur.packingByDate.entries()),
      packingCumulative: cur.packingCumulative,
      orderQty: cur.orderQty,
      orderQtyDateIso: cur.orderQtyDateIso,
      dailyTargetQty: cur.dailyTargetQty,
      dailyTargetDateIso: cur.dailyTargetDateIso,
      remarks: Array.from(cur.remarks),
      foFullQtyReleased: cur.foFullQtyReleased,
    });
    const joinedRemark = Array.from(cur.remarks).join(' · ').trim();
    let finalInput: number | null = null;
    if (cur.inputByDate.size > 0) {
      if (cur.inputCumulative) {
        const latest = Array.from(cur.inputByDate.keys()).sort().pop() || options.referenceDateIso;
        finalInput = cur.inputByDate.get(latest) ?? null;
      } else {
        let sum = 0;
        for (const q of cur.inputByDate.values()) sum += q;
        finalInput = sum;
      }
    }
    let finalOutput: number | null = null;
    if (cur.outputByDate.size > 0) {
      if (cur.outputCumulative) {
        const latest = Array.from(cur.outputByDate.keys()).sort().pop() || options.referenceDateIso;
        finalOutput = cur.outputByDate.get(latest) ?? null;
      } else {
        let sum = 0;
        for (const q of cur.outputByDate.values()) sum += q;
        finalOutput = sum;
      }
    }
    let finalPacking: number | null = null;
    if (cur.packingByDate.size > 0) {
      if (cur.packingCumulative) {
        const latest = Array.from(cur.packingByDate.keys()).sort().pop() || options.referenceDateIso;
        finalPacking = cur.packingByDate.get(latest) ?? null;
      } else {
        let sum = 0;
        for (const q of cur.packingByDate.values()) sum += q;
        finalPacking = sum;
      }
    }

    if (
      cur.orderQty !== null ||
      cur.dailyTargetQty !== null ||
      finalInput !== null ||
      finalOutput !== null ||
      finalPacking !== null ||
      joinedRemark.length > 0 ||
      cur.foFullQtyReleased
    ) {
      recordUpdates.push({
        primaryRecordId: cur.primaryRecordId,
        recordIds: Array.from(cur.allRecordIds),
        plannedQty: cur.orderQty,
        dailyTargetQty: cur.dailyTargetQty,
        cuttingInputQty: finalInput,
        outputQty: finalOutput,
        packingQty: finalPacking,
        sheetRemark: joinedRemark || undefined,
        foFullQtyReleased: cur.foFullQtyReleased,
      });
    }

    if (cur.cuttingByDate.size > 0) {
      const latestDate =
        Array.from(cur.cuttingByDate.keys()).sort().pop() || options.referenceDateIso;
      let finalCut = 0;
      if (cur.cuttingCumulative) {
        finalCut = cur.cuttingByDate.get(latestDate) ?? 0;
      } else {
        for (const q of cur.cuttingByDate.values()) finalCut += q;
      }
      if (finalCut > 0) {
        totalQty += finalCut;
        entries.push({
          id: `SHEET-${cur.primaryRecordId}-${latestDate}`,
          dateIso: latestDate,
          recordId: cur.primaryRecordId,
          factory: cur.factory,
          line: cur.line,
          pgNumber: cur.pgNumber,
          style: cur.style,
          cuttingQty: finalCut,
          remarks: joinedRemark
            ? `Latest Total Cut (${latestDate}) · ${joinedRemark}`
            : `Latest Total Cut (${latestDate})`,
          source: 'sheet',
        });
      }
    }
  }

  entries.sort((a, b) => b.dateIso.localeCompare(a.dateIso));
  return {
    entries,
    recordUpdates,
    productionRows: mergeProductionRowsList(allProdRows, false),
    validationIssues: allIssues,
    unmappedHeaders: allUnmapped,
    matchedRows,
    unmatchedCount,
    sampleUnmatched,
    totalQty,
    detectedLayout,
    dateBuckets,
  };
}

function mergeCookiesFromHeaders(cookieMap: Map<string, string>, headers: Headers): void {
  const getSetCookie = (headers as unknown as { getSetCookie?: () => string[] }).getSetCookie;
  const rawList = typeof getSetCookie === 'function' ? getSetCookie.call(headers) : [];
  if (rawList.length === 0) {
    const single = headers.get('set-cookie');
    if (single) rawList.push(single);
  }
  for (const cookieStr of rawList) {
    const firstPair = cookieStr.split(';')[0]?.trim();
    if (!firstPair) continue;
    const eqIdx = firstPair.indexOf('=');
    if (eqIdx > 0) {
      const name = firstPair.slice(0, eqIdx).trim();
      const val = firstPair.slice(eqIdx + 1).trim();
      cookieMap.set(name, val);
    }
  }
}

function buildCookieHeader(cookieMap: Map<string, string>): string {
  return Array.from(cookieMap.entries())
    .map(([k, v]) => `${k}=${v}`)
    .join('; ');
}

async function fetchSheetPayloadOnce(targetUrl: string, assertUrlSafe: (url: string) => Promise<unknown>, maxUploadBytes = DEFAULT_MAX_UPLOAD_BYTES): Promise<FetchedSheetPayload> {
  let currentUrl = targetUrl;
  // Bypass CDN / Google Sheets / SharePoint caches on initial hop without breaking signed redirect URLs
  try {
    const busted = new URL(currentUrl);
    busted.searchParams.set('_ts', String(Date.now()));
    busted.searchParams.set('_cb', Math.random().toString(36).slice(2, 8));
    currentUrl = busted.toString();
  } catch {
    // Fallback to raw targetUrl if URL constructor throws (caught below by assertUrlSafe)
  }
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 20_000);
  const cookieJar = new Map<string, string>();

  try {
    let finalResponse: Response | null = null;
    for (let hop = 0; hop < 10; hop++) {
      await assertUrlSafe(currentUrl);
      const reqHeaders: Record<string, string> = {
        Accept:
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,text/csv,text/plain,*/*',
        'User-Agent':
          'Mozilla/5.0 (compatible; AlexApparels-Planning-Sync/1.0)',
        'Cache-Control': 'no-cache, no-store, max-age=0',
        Pragma: 'no-cache',
      };
      if (cookieJar.size > 0) {
        reqHeaders.Cookie = buildCookieHeader(cookieJar);
      }

      const res = await fetch(currentUrl, {
        method: 'GET',
        redirect: 'manual',
        signal: controller.signal,
        headers: reqHeaders,
      });

      mergeCookiesFromHeaders(cookieJar, res.headers);

      if (res.status >= 300 && res.status < 400) {
        const location = res.headers.get('location');
        if (!location) {
          finalResponse = res;
          break;
        }
        currentUrl = new URL(location, currentUrl).toString();
        continue;
      }

      finalResponse = res;
      break;
    }

    if (!finalResponse) {
      throw new Error('Too many redirects while fetching online sheet.');
    }

    if (!finalResponse.ok) {
      throw new Error(
        `Sheet returned HTTP ${finalResponse.status}. Confirm the SharePoint/Google Sheet link is shared as "Anyone with the link can view", or upload the .xlsx file directly below.`
      );
    }

    const declaredLength = Number(finalResponse.headers.get('content-length') || 0);
    if (Number.isFinite(declaredLength) && declaredLength > maxUploadBytes) {
      throw new Error('Remote sheet file exceeds the 15 MB size limit.');
    }

    const arrayBuf = await finalResponse.arrayBuffer();
    if (arrayBuf.byteLength > maxUploadBytes) {
      throw new Error('Remote sheet file exceeds the 15 MB size limit.');
    }
    const buffer = Buffer.from(arrayBuf);
    const contentType = (finalResponse.headers.get('content-type') || '').toLowerCase();

    const isZipMagic = buffer.length >= 2 && buffer[0] === 0x50 && buffer[1] === 0x4b;
    const isXlsxContentType =
      contentType.includes('spreadsheetml') ||
      contentType.includes('ms-excel') ||
      (contentType.includes('octet-stream') && isZipMagic);

    if (isZipMagic || isXlsxContentType) {
      return {
        kind: 'xlsx',
        buffer,
        text: '',
      };
    }

    const text = buffer.toString('utf8');
    const head = text.trimStart().slice(0, 400).toLowerCase();
    if (head.startsWith('<!doctype html') || head.startsWith('<html')) {
      if (
        text.includes('accounts.google.com') ||
        text.includes('ServiceLogin') ||
        text.includes('login.microsoftonline.com') ||
        text.includes('Sign in')
      ) {
        throw new Error(
          'Online link requires login. Set sharing to "Anyone with the link (Viewer)" or upload the .xlsx file directly below.'
        );
      }
      throw new Error(
        'The URL returned an HTML webpage instead of Excel/CSV data. Paste a SharePoint/Google Sheet link or upload the .xlsx file directly.'
      );
    }

    return {
      kind: 'csv',
      buffer,
      text,
    };
  } finally {
    clearTimeout(timer);
  }
}

export async function fetchSheetPayload(
  rawUrl: string,
  assertUrlSafe: (url: string) => Promise<unknown>,
  maxUploadBytes = DEFAULT_MAX_UPLOAD_BYTES,
  preferCsv = false
): Promise<FetchedSheetPayload> {
  const resolvedUrl = resolveSheetCsvUrl(rawUrl, preferCsv);
  try {
    return await fetchSheetPayloadOnce(resolvedUrl, assertUrlSafe, maxUploadBytes);
  } catch (err) {
    if (
      resolvedUrl.includes('docs.google.com/spreadsheets/d/') &&
      resolvedUrl.includes('format=xlsx')
    ) {
      const csvFallbackUrl = resolvedUrl.replace('format=xlsx', 'format=csv');
      return await fetchSheetPayloadOnce(csvFallbackUrl, assertUrlSafe, maxUploadBytes);
    }
    throw err;
  }
}

export async function runCuttingSheetSyncCore(params: {
  trigger: 'Auto' | 'Manual';
  force?: boolean;
}, deps: CuttingSheetSyncDeps): Promise<{
  ok: boolean;
  updated: boolean;
  records: PlanningRecord[];
  cuttingEntries: DailyCuttingEntry[];
  productionRows: NormalizedProductionRow[];
  syncSummary?: ProductionSyncSummary;
  cuttingSheetSync: CuttingSheetSyncConfig;
  message: string;
}> {
  const maxUploadBytes = deps.maxUploadBytes ?? DEFAULT_MAX_UPLOAD_BYTES;
  const state = await deps.getState();
  const cfg = state.cuttingSheetSync;
  const nowIso = new Date().toISOString();
  const sources = collectConfiguredSheetSources(cfg);

  if (sources.length === 0) {
    const errMsg = 'No online cutting, output, or packing sheet URL configured yet.';
    const nextState = await deps.applySynced({
      replaceSheetEntries: false,
      syncPatch: {
        lastCheckedAtIso: nowIso,
        lastStatus: 'Error',
        lastMessage: errMsg,
      },
    });
    return {
      ok: false,
      updated: false,
      records: nextState.records,
      cuttingEntries: nextState.cuttingEntries,
      productionRows: nextState.productionRows ?? [],
      syncSummary: nextState.cuttingSheetSync.productionSyncSummary,
      cuttingSheetSync: nextState.cuttingSheetSync,
      message: errMsg,
    };
  }

  const fetchedPayloads: Array<{
    label: string;
    url: string;
    defaultFactory?: FactoryName;
    sheetRole: SheetSyncRole;
    fetched: FetchedSheetPayload;
  }> = [];
  const sourceErrors: string[] = [];
  const factoryStatusesPatch: FactorySyncStatusMap = {};

  for (const src of sources) {
    try {
      const fetched = await fetchSheetPayload(
        src.url,
        deps.assertUrlSafe,
        maxUploadBytes,
        Boolean(deps.preferCsv)
      );
      fetchedPayloads.push({ ...src, fetched });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to fetch online sheet.';
      sourceErrors.push(`${src.label}: ${msg}`);
      if (src.defaultFactory && src.sheetRole === 'cutting') {
        factoryStatusesPatch[src.defaultFactory] = {
          status: 'Error',
          lastSyncedAtIso: nowIso,
          entriesCount: 0,
          totalQty: 0,
          message: msg,
        };
      }
    }
  }

  if (fetchedPayloads.length === 0) {
    const errMsg = sourceErrors.join(' | ') || 'Failed to fetch online cutting / packing sheet.';
    const logEntry: CuttingSheetSyncLog = {
      id: `CSYNC-${Date.now().toString(36).toUpperCase()}`,
      syncedAtIso: nowIso,
      trigger: params.trigger,
      status: 'Error',
      matchedRows: 0,
      unmatchedCount: 0,
      totalQty: 0,
      message: errMsg,
    };
    const nextState = await deps.applySynced({
      replaceSheetEntries: false,
      syncPatch: {
        lastCheckedAtIso: nowIso,
        lastStatus: 'Error',
        lastMessage: errMsg,
        factoryStatuses: factoryStatusesPatch,
      },
      logEntry,
    });
    return {
      ok: false,
      updated: false,
      records: nextState.records,
      cuttingEntries: nextState.cuttingEntries,
      productionRows: nextState.productionRows ?? [],
      syncSummary: nextState.cuttingSheetSync.productionSyncSummary,
      cuttingSheetSync: nextState.cuttingSheetSync,
      message: errMsg,
    };
  }

  let hash: string;
  if (deps.preferCsv) {
    hash = fastBufferHashHex(
      `${cfg.syncMode}::`,
      fetchedPayloads.map((p) => ({
        tag: `${p.sheetRole}:${p.label}:${p.url}:`,
        buffer: p.fetched.buffer,
      }))
    );
  } else {
    const hashObj = crypto.createHash('sha256').update(`${cfg.syncMode}::`);
    for (const p of fetchedPayloads) {
      hashObj.update(`${p.sheetRole}:${p.label}:${p.url}:`);
      hashObj.update(p.fetched.buffer);
      hashObj.update('\n---SHEET---\n');
    }
    hash = hashObj.digest('hex');
  }

  if (
    !params.force &&
    sourceErrors.length === 0 &&
    hash === cfg.lastContentHash &&
    cfg.lastStatus === 'Success' &&
    cfg.productionSyncSummary?.lastSyncedAtIso
  ) {
    const nextState = await deps.applySynced({
      replaceSheetEntries: false,
      syncPatch: {
        lastCheckedAtIso: nowIso,
        lastStatus: 'Success',
        lastMessage: `Checked at ${nowIso.slice(11, 16)} UTC — All linked sheets up to date (${cfg.lastMatchedCount} PGs, ${cfg.lastTotalQty.toLocaleString()} pcs cut${cfg.lastOutputMatchedCount ? `, ${cfg.lastOutputMatchedCount} PGs / ${(cfg.lastOutputTotalQty ?? 0).toLocaleString()} pcs output` : ''}${cfg.lastPackingMatchedCount ? `, ${cfg.lastPackingMatchedCount} PGs / ${(cfg.lastPackingTotalQty ?? 0).toLocaleString()} pcs packed` : ''}).`,
      },
    });
    return {
      ok: true,
      updated: false,
      records: nextState.records,
      cuttingEntries: nextState.cuttingEntries,
      productionRows: nextState.productionRows ?? [],
      syncSummary: nextState.cuttingSheetSync.productionSyncSummary,
      cuttingSheetSync: nextState.cuttingSheetSync,
      message: nextState.cuttingSheetSync.lastMessage,
    };
  }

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
  let totalMatchedRows = 0;
  let totalUnmatched = 0;
  const allSamples: string[] = [];

  const recordById = new Map<string, PlanningRecord>();
  for (const rec of state.records) {
    recordById.set(rec.id, rec);
  }
  const recordIndex = buildRecordLookupIndex(state.records);
  for (const payload of fetchedPayloads) {
    try {
      const parsed =
        payload.fetched.kind === 'xlsx'
          ? await parseOnlineCuttingXlsxBuffer({
              buffer: payload.fetched.buffer,
              records: state.records,
              referenceDateIso: state.referenceDateIso,
              syncMode: cfg.syncMode,
              defaultFactory: payload.defaultFactory ?? null,
              sourceLabel: `${payload.label} ${payload.url}`,
              sheetRole: payload.sheetRole,
            })
          : parseOnlineCuttingSheetCsv({
              csvText: payload.fetched.text,
              records: state.records,
              referenceDateIso: state.referenceDateIso,
              syncMode: cfg.syncMode,
              defaultFactory: payload.defaultFactory,
              sheetRole: payload.sheetRole,
              recordIndex,
            });

      totalMatchedRows += parsed.matchedRows;
      totalUnmatched += parsed.unmatchedCount;
      for (const s of parsed.sampleUnmatched) {
        if (allSamples.length < 6 && !allSamples.includes(s)) {
          allSamples.push(s);
        }
      }
      for (const prow of parsed.productionRows) {
        collectedAllProdRows.push(prow);
      }
      for (const uh of parsed.unmappedHeaders) {
        if (!collectedUnmappedHeaders.includes(uh)) collectedUnmappedHeaders.push(uh);
      }
      for (const vi of parsed.validationIssues) {
        if (collectedValidationIssues.length < 100) collectedValidationIssues.push(vi);
      }

      if (
        payload.sheetRole === 'cutting' &&
        payload.defaultFactory &&
        (parsed.entries.length > 0 || parsed.recordUpdates.length > 0)
      ) {
        scopedFactories.add(payload.defaultFactory);
      }
      for (const upd of parsed.recordUpdates) {
        const key = upd.primaryRecordId || upd.recordIds[0] || '';
        if (!key) continue;
        const matchedRec = recordById.get(key);
        if (matchedRec) updatedFactories.add(matchedRec.factory);

        const prev = mergedUpdatesMap.get(key);
        if (prev) {
          for (const rid of upd.recordIds) prev.recordIds.add(rid);
          if (upd.plannedQty !== undefined && upd.plannedQty !== null) {
            prev.plannedQty = upd.plannedQty;
          }
          if (upd.dailyTargetQty !== undefined && upd.dailyTargetQty !== null) {
            prev.dailyTargetQty = upd.dailyTargetQty;
          }
          if (upd.cuttingInputQty !== undefined && upd.cuttingInputQty !== null) {
            prev.cuttingInputQty = upd.cuttingInputQty;
          }
          if (upd.outputQty !== undefined && upd.outputQty !== null) {
            prev.outputQty = upd.outputQty;
          }
          if (upd.packingQty !== undefined && upd.packingQty !== null) {
            prev.packingQty = upd.packingQty;
          }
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

      if (payload.defaultFactory) {
        const facEntries = parsed.entries.filter((e) => e.factory === payload.defaultFactory);
        const facQty = facEntries.reduce((sum, e) => sum + e.cuttingQty, 0);
        const facOutUpdates = parsed.recordUpdates.filter(
          (u) => u.outputQty !== undefined && u.outputQty !== null
        );
        const facOutQty = facOutUpdates.reduce((sum, u) => sum + (u.outputQty || 0), 0);
        const facPackUpdates = parsed.recordUpdates.filter(
          (u) => u.packingQty !== undefined && u.packingQty !== null
        );
        const facPackQty = facPackUpdates.reduce((sum, u) => sum + (u.packingQty || 0), 0);
        const facPgUpdatesCount = parsed.recordUpdates.length;
        const prevFacStatus = factoryStatusesPatch[payload.defaultFactory];
        if (payload.sheetRole === 'output' && prevFacStatus && prevFacStatus.status === 'Success') {
          factoryStatusesPatch[payload.defaultFactory] = {
            ...prevFacStatus,
            lastSyncedAtIso: nowIso,
            message:
              facOutUpdates.length > 0
                ? `${prevFacStatus.message} · Output: ${facOutUpdates.length} PGs (${facOutQty.toLocaleString()} pcs)`
                : prevFacStatus.message,
          };
        } else if (payload.sheetRole === 'packing' && prevFacStatus && prevFacStatus.status === 'Success') {
          factoryStatusesPatch[payload.defaultFactory] = {
            ...prevFacStatus,
            lastSyncedAtIso: nowIso,
            message:
              facPackUpdates.length > 0
                ? `${prevFacStatus.message} · Packing: ${facPackUpdates.length} PGs (${facPackQty.toLocaleString()} pcs)`
                : prevFacStatus.message,
          };
        } else {
          factoryStatusesPatch[payload.defaultFactory] = {
            status: facEntries.length > 0 || facPgUpdatesCount > 0 ? 'Success' : 'Error',
            lastSyncedAtIso: nowIso,
            entriesCount: facEntries.length,
            totalQty: facQty,
            message:
              facEntries.length > 0
                ? `Latest PG cut: ${facEntries.length} PGs (${facQty.toLocaleString()} pcs)${facOutUpdates.length > 0 ? ` · Output: ${facOutUpdates.length} PGs (${facOutQty.toLocaleString()} pcs)` : ''}${facPackUpdates.length > 0 ? ` · Packed: ${facPackUpdates.length} PGs (${facPackQty.toLocaleString()} pcs)` : ''}`
                : facOutUpdates.length > 0
                  ? `Collected Output Qty for ${facOutUpdates.length} PG(s) (${facOutQty.toLocaleString()} pcs)`
                  : facPackUpdates.length > 0
                    ? `Collected Packing Qty for ${facPackUpdates.length} PG(s) (${facPackQty.toLocaleString()} pcs)`
                    : facPgUpdatesCount > 0
                      ? `Updated Order Qty & Target for ${facPgUpdatesCount} PG(s)`
                      : parsed.unmatchedCount > 0
                        ? `0 of ${parsed.unmatchedCount} PG# matched Master Plan`
                        : 'No PG# cutting, output, packing, or order qty found yet',
          };
        }
      } else {
        for (const fac of ALLOWED_FACTORIES) {
          const facEntries = parsed.entries.filter((e) => e.factory === fac);
          const facOutUpdates = parsed.recordUpdates.filter((u) => {
            if (u.outputQty === undefined || u.outputQty === null) return false;
            const rec = state.records.find((r) => r.id === (u.primaryRecordId || u.recordIds[0]));
            return rec?.factory === fac;
          });
          const facPackUpdates = parsed.recordUpdates.filter((u) => {
            if (u.packingQty === undefined || u.packingQty === null) return false;
            const rec = state.records.find((r) => r.id === (u.primaryRecordId || u.recordIds[0]));
            return rec?.factory === fac;
          });
          if (facEntries.length > 0 || facOutUpdates.length > 0 || facPackUpdates.length > 0) {
            const facQty = facEntries.reduce((sum, e) => sum + e.cuttingQty, 0);
            const facOutQty = facOutUpdates.reduce((sum, u) => sum + (u.outputQty || 0), 0);
            const facPackQty = facPackUpdates.reduce((sum, u) => sum + (u.packingQty || 0), 0);
            const prevFacStatus = factoryStatusesPatch[fac];
            if (payload.sheetRole === 'output' && prevFacStatus && prevFacStatus.status === 'Success') {
              factoryStatusesPatch[fac] = {
                ...prevFacStatus,
                lastSyncedAtIso: nowIso,
                message:
                  facOutUpdates.length > 0
                    ? `${prevFacStatus.message} · Output: ${facOutUpdates.length} PGs (${facOutQty.toLocaleString()} pcs)`
                    : prevFacStatus.message,
              };
            } else if (payload.sheetRole === 'packing' && prevFacStatus && prevFacStatus.status === 'Success') {
              factoryStatusesPatch[fac] = {
                ...prevFacStatus,
                lastSyncedAtIso: nowIso,
                message:
                  facPackUpdates.length > 0
                    ? `${prevFacStatus.message} · Packing: ${facPackUpdates.length} PGs (${facPackQty.toLocaleString()} pcs)`
                    : prevFacStatus.message,
              };
            } else {
              factoryStatusesPatch[fac] = {
                status: 'Success',
                lastSyncedAtIso: nowIso,
                entriesCount: facEntries.length,
                totalQty: facQty,
                message:
                  facEntries.length > 0
                    ? `Latest PG cut: ${facEntries.length} PGs (${facQty.toLocaleString()} pcs)${facOutUpdates.length > 0 ? ` · Output: ${facOutUpdates.length} PGs` : ''}${facPackUpdates.length > 0 ? ` · Packed: ${facPackUpdates.length} PGs` : ''}`
                    : facOutUpdates.length > 0
                      ? `Collected Output Qty: ${facOutUpdates.length} PGs (${facOutQty.toLocaleString()} pcs)`
                      : `Collected Packing Qty: ${facPackUpdates.length} PGs (${facPackQty.toLocaleString()} pcs)`,
              };
            }
          }
        }
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to parse online sheet.';
      sourceErrors.push(`${payload.label}: ${msg}`);
      if (payload.defaultFactory && !factoryStatusesPatch[payload.defaultFactory]) {
        factoryStatusesPatch[payload.defaultFactory] = {
          status: 'Error',
          lastSyncedAtIso: nowIso,
          entriesCount: 0,
          totalQty: 0,
          message: msg,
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
  const releasedUpdatesCount = recordUpdates.filter((u) => u.foFullQtyReleased).length;
  const outputUpdates = recordUpdates.filter(
    (u) => u.outputQty !== undefined && u.outputQty !== null
  );
  const outputUpdatesCount = outputUpdates.length;
  const outputBatchQty = outputUpdates.reduce((sum, u) => sum + (u.outputQty || 0), 0);
  const packingUpdates = recordUpdates.filter(
    (u) => u.packingQty !== undefined && u.packingQty !== null
  );
  const packingUpdatesCount = packingUpdates.length;
  const packingBatchQty = packingUpdates.reduce((sum, u) => sum + (u.packingQty || 0), 0);
  const cuttingInputUpdatesCount = recordUpdates.filter(
    (u) => u.cuttingInputQty !== undefined && u.cuttingInputQty !== null
  ).length;
  const batchQty = syncedEntries.reduce((sum, e) => sum + e.cuttingQty, 0);
  const canReplaceEntries = syncedEntries.length > 0 && scopedFactories.size > 0;
  const hasAnyUpdate = canReplaceEntries || recordUpdates.length > 0;
  const factoryScopeLabel = Array.from(updatedFactories).join(', ') || 'Master Plan';

  let summaryMsg = '';
  if (syncedEntries.length > 0 || recordUpdates.length > 0) {
    const parts: string[] = [];
    if (syncedEntries.length > 0) {
      parts.push(`${syncedEntries.length} PG latest cutting totals (${batchQty.toLocaleString()} pcs)`);
    }
    if (outputUpdatesCount > 0) {
      parts.push(`Output Qty for ${outputUpdatesCount} PG(s) (${outputBatchQty.toLocaleString()} pcs)`);
    }
    if (packingUpdatesCount > 0) {
      parts.push(`Packing Qty for ${packingUpdatesCount} PG(s) (${packingBatchQty.toLocaleString()} pcs)`);
    }
    if (cuttingInputUpdatesCount > 0) {
      parts.push(`Cutting Input (${cuttingInputUpdatesCount} PGs)`);
    }
    const orderOrTargetCount = recordUpdates.filter(
      (u) => u.plannedQty !== null || u.dailyTargetQty !== null || Boolean(u.sheetRemark) || u.foFullQtyReleased
    ).length;
    if (orderOrTargetCount > 0) {
      parts.push(`Order Qty / Target / Remarks (${orderOrTargetCount} PGs${releasedUpdatesCount > 0 ? `, ${releasedUpdatesCount} Full Qty Released` : ''})`);
    }
    summaryMsg = `Synced ${parts.join(' · ')} across ${factoryScopeLabel}.${
      totalUnmatched > 0 ? ` ${totalUnmatched} PG#/tab(s) not in Master Plan.` : ''
    }`;
  } else if (totalUnmatched > 0) {
    summaryMsg = `Connected to sheet, but 0 of ${totalUnmatched} PG# rows matched Master Plan (${allSamples.slice(0, 3).join(', ')}).`;
  } else {
    summaryMsg = 'Connected to sheet, but no PG# cutting, output, packing, or order qty rows were found yet.';
  }
  if (sourceErrors.length > 0) {
    summaryMsg += ` Errors: ${sourceErrors.join(' | ')}`;
  }

  const mergedProdRows = mergeProductionRowsList(collectedAllProdRows, false);
  const overallOk = hasAnyUpdate || mergedProdRows.length > 0 || sourceErrors.length === 0;
  const logEntry: CuttingSheetSyncLog = {
    id: `CSYNC-${Date.now().toString(36).toUpperCase()}`,
    syncedAtIso: nowIso,
    trigger: params.trigger,
    status:
      sourceErrors.length > 0 && !hasAnyUpdate && mergedProdRows.length === 0
        ? 'Error'
        : hash === cfg.lastContentHash
          ? 'Up to Date'
          : 'Updated',
    matchedRows: totalMatchedRows,
    unmatchedCount: totalUnmatched,
    totalQty: batchQty,
    message: summaryMsg,
    sampleUnmatched: allSamples.length > 0 ? allSamples : undefined,
  };

  const nextState = await deps.applySynced({
    syncedEntries: canReplaceEntries ? syncedEntries : undefined,
    replaceSheetEntries: canReplaceEntries,
    scopedFactories: Array.from(scopedFactories),
    recordUpdates,
    productionRows: mergedProdRows,
    replaceProductionRows: sourceErrors.length === 0,
    validationIssues: collectedValidationIssues,
    unmappedHeaders: collectedUnmappedHeaders,
    syncPatch: {
      lastCheckedAtIso: nowIso,
      lastUpdatedAtIso: hasAnyUpdate ? nowIso : cfg.lastUpdatedAtIso,
      lastStatus: sourceErrors.length > 0 ? 'Error' : 'Success',
      lastMessage: summaryMsg,
      lastContentHash: sourceErrors.length === 0 ? hash : cfg.lastContentHash,
      lastUnmatchedCount: totalUnmatched,
      factoryStatuses: factoryStatusesPatch,
    },
    logEntry,
  });

  const nextSummary = nextState.cuttingSheetSync.productionSyncSummary;
  const prodDiffChanged =
    ((nextSummary?.addedCount ?? 0) +
      (nextSummary?.editedCount ?? 0) +
      (nextSummary?.deletedCount ?? 0)) >
    0;

  return {
    ok: overallOk,
    updated: hasAnyUpdate || prodDiffChanged,
    records: nextState.records,
    cuttingEntries: nextState.cuttingEntries,
    productionRows: nextState.productionRows ?? [],
    syncSummary: nextSummary,
    cuttingSheetSync: nextState.cuttingSheetSync,
    message: summaryMsg,
  };
}

export async function importCuttingFileBufferCore(params: {
  fileName: string;
  buffer?: Buffer;
  csvText?: string;
  defaultFactory?: FactoryName | null;
}, deps: CuttingSheetSyncDeps): Promise<{
  ok: boolean;
  records: PlanningRecord[];
  cuttingEntries: DailyCuttingEntry[];
  productionRows: NormalizedProductionRow[];
  syncSummary?: ProductionSyncSummary;
  cuttingSheetSync: CuttingSheetSyncConfig;
  message: string;
}> {
  const maxUploadBytes = deps.maxUploadBytes ?? DEFAULT_MAX_UPLOAD_BYTES;
  const state = await deps.getState();
  const cfg = state.cuttingSheetSync;
  const nowIso = new Date().toISOString();

  try {
    if (params.buffer && params.buffer.length > maxUploadBytes) {
      throw new Error('Uploaded file exceeds the 15 MB size limit.');
    }
    if (params.csvText && Buffer.byteLength(params.csvText, 'utf8') > maxUploadBytes) {
      throw new Error('Uploaded CSV file exceeds the 15 MB size limit.');
    }
    const isXlsx =
      params.fileName.toLowerCase().endsWith('.xlsx') ||
      (params.buffer &&
        params.buffer.length >= 2 &&
        params.buffer[0] === 0x50 &&
        params.buffer[1] === 0x4b);

    const parsed = isXlsx
      ? await parseOnlineCuttingXlsxBuffer({
          buffer: params.buffer!,
          records: state.records,
          referenceDateIso: state.referenceDateIso,
          syncMode: cfg.syncMode,
          defaultFactory: params.defaultFactory ?? null,
          sourceLabel: params.fileName,
        })
      : parseOnlineCuttingSheetCsv({
          csvText: params.csvText ?? params.buffer?.toString('utf8') ?? '',
          records: state.records,
          referenceDateIso: state.referenceDateIso,
          syncMode: cfg.syncMode,
          defaultFactory: params.defaultFactory ?? undefined,
        });

    const batchQty = parsed.entries.reduce((sum, e) => sum + e.cuttingQty, 0);
    const scopedFactories = new Set<FactoryName>();
    for (const entry of parsed.entries) {
      scopedFactories.add(entry.factory);
    }
    if (params.defaultFactory) {
      scopedFactories.add(params.defaultFactory);
    } else if (parsed.recordUpdates.length > 0) {
      for (const upd of parsed.recordUpdates) {
        for (const rid of upd.recordIds) {
          const rec = state.records.find((r) => r.id === rid);
          if (rec) scopedFactories.add(rec.factory);
        }
      }
    }

    const factoryStatusesPatch: FactorySyncStatusMap = {};
    for (const fac of scopedFactories) {
      const facEntries = parsed.entries.filter((e) => e.factory === fac);
      const facQty = facEntries.reduce((sum, e) => sum + e.cuttingQty, 0);
      factoryStatusesPatch[fac] = {
        status: facEntries.length > 0 || parsed.recordUpdates.length > 0 ? 'Success' : 'Error',
        lastSyncedAtIso: nowIso,
        entriesCount: facEntries.length,
        totalQty: facQty,
        message:
          facEntries.length > 0
            ? `Uploaded ${facEntries.length} PGs (${facQty.toLocaleString()} pcs)`
            : parsed.recordUpdates.length > 0
              ? `Updated Order Qty & Daily Target for ${parsed.recordUpdates.length} PG(s)`
              : '0 matching entries found in uploaded file',
      };
    }

    const canReplaceEntries = parsed.entries.length > 0 && scopedFactories.size > 0;
    const hasAnyUpdate = canReplaceEntries || parsed.recordUpdates.length > 0;
    const factoryLabel =
      scopedFactories.size > 0 ? Array.from(scopedFactories).join(', ') : 'Master Plan';

    const orderQtyUpdatedCount = parsed.recordUpdates.filter(
      (u) => u.plannedQty !== undefined && u.plannedQty !== null
    ).length;
    const targetUpdatedCount = parsed.recordUpdates.filter(
      (u) => u.dailyTargetQty !== undefined && u.dailyTargetQty !== null
    ).length;
    const outputUpdatedCount = parsed.recordUpdates.filter(
      (u) => u.outputQty !== undefined && u.outputQty !== null
    ).length;
    const packingUpdatedCount = parsed.recordUpdates.filter(
      (u) => u.packingQty !== undefined && u.packingQty !== null
    ).length;
    const releasedUpdatedCount = parsed.recordUpdates.filter(
      (u) => u.foFullQtyReleased
    ).length;

    const summaryMsg = hasAnyUpdate
      ? `Uploaded "${params.fileName}" for ${factoryLabel}: latest cutting totals for ${parsed.entries.length} PG(s) (${batchQty.toLocaleString()} pcs), filled Order Qty (${orderQtyUpdatedCount} PGs), Output Qty (${outputUpdatedCount} PGs), Packing Qty (${packingUpdatedCount} PGs), Daily Target (${targetUpdatedCount} PGs)${releasedUpdatedCount > 0 ? `, Full Qty Released (${releasedUpdatedCount} PGs)` : ''}. Other factories preserved.${
          parsed.unmatchedCount > 0 ? ` ${parsed.unmatchedCount} PG#/tab(s) not in Master Plan.` : ''
        }`
      : parsed.unmatchedCount > 0
        ? `Uploaded "${params.fileName}", but 0 of ${parsed.unmatchedCount} PG# items matched current Master Plan (${parsed.sampleUnmatched.slice(0, 3).join(', ')}). Existing data kept unchanged.`
        : `Uploaded "${params.fileName}", but no PG# order qty, cutting, output, or packing rows were found. Existing data kept unchanged.`;

    const logEntry: CuttingSheetSyncLog = {
      id: `CUPL-${Date.now().toString(36).toUpperCase()}`,
      syncedAtIso: nowIso,
      trigger: 'Upload',
      status: hasAnyUpdate ? 'Updated' : 'Error',
      matchedRows: parsed.matchedRows,
      unmatchedCount: parsed.unmatchedCount,
      totalQty: batchQty,
      message: summaryMsg,
      sampleUnmatched: parsed.sampleUnmatched.length > 0 ? parsed.sampleUnmatched : undefined,
    };

    const nextState = await deps.applySynced({
      syncedEntries: canReplaceEntries ? parsed.entries : undefined,
      replaceSheetEntries: canReplaceEntries,
      scopedFactories: Array.from(scopedFactories),
      recordUpdates: parsed.recordUpdates,
      productionRows: parsed.productionRows,
      replaceProductionRows: false,
      validationIssues: parsed.validationIssues,
      unmappedHeaders: parsed.unmappedHeaders,
      syncPatch: {
        lastCheckedAtIso: nowIso,
        lastUpdatedAtIso: hasAnyUpdate ? nowIso : cfg.lastUpdatedAtIso,
        lastStatus: hasAnyUpdate ? 'Success' : 'Error',
        lastMessage: summaryMsg,
        lastUnmatchedCount: parsed.unmatchedCount,
        factoryStatuses: factoryStatusesPatch,
      },
      logEntry,
    });

    return {
      ok: hasAnyUpdate || parsed.productionRows.length > 0,
      records: nextState.records,
      cuttingEntries: nextState.cuttingEntries,
      productionRows: nextState.productionRows ?? [],
      syncSummary: nextState.cuttingSheetSync.productionSyncSummary,
      cuttingSheetSync: nextState.cuttingSheetSync,
      message: summaryMsg,
    };
  } catch (err) {
    const errMsg =
      err instanceof Error ? err.message : `Failed to parse uploaded file "${params.fileName}".`;
    const logEntry: CuttingSheetSyncLog = {
      id: `CUPL-${Date.now().toString(36).toUpperCase()}`,
      syncedAtIso: nowIso,
      trigger: 'Upload',
      status: 'Error',
      matchedRows: 0,
      unmatchedCount: 0,
      totalQty: 0,
      message: errMsg,
    };
    const nextState = await deps.applySynced({
      replaceSheetEntries: false,
      syncPatch: {
        lastCheckedAtIso: nowIso,
        lastStatus: 'Error',
        lastMessage: errMsg,
      },
      logEntry,
    });
    return {
      ok: false,
      records: nextState.records,
      cuttingEntries: nextState.cuttingEntries,
      productionRows: nextState.productionRows ?? [],
      syncSummary: nextState.cuttingSheetSync.productionSyncSummary,
      cuttingSheetSync: nextState.cuttingSheetSync,
      message: errMsg,
    };
  }
}

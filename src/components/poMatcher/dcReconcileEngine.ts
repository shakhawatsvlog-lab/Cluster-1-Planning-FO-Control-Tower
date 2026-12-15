import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import {
  extractPgFromSheetName,
  inferFactoryNameFromFileName,
  normalizePgKey,
} from './poMatcherEngine.ts';
import type {
  DcDiscrepancyItem,
  DcEvidenceRef,
  DcFactorySummaryMetric,
  DcFilterTab,
  DcPgSummaryMetric,
  DcReconciliationResult,
  DcReconciliationRow,
  DcReconciliationSummary,
  DcSizeComparison,
  DiscrepancyType,
  FactoryDcRow,
  FactoryDcSection,
  FactoryDcSheetTab,
  FactoryDcWorkbook,
  OcrConfidence,
  ReconcileRowStatus,
  SizeMappingEntry,
  SourceDcRecord,
} from './dcReconcileTypes.ts';

const BLOCKED_PROTO_KEYS = new Set(['__proto__', 'constructor', 'prototype']);

const MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTH_INDEX_BY_ABBR: Record<string, number> = {
  jan: 1,
  january: 1,
  feb: 2,
  february: 2,
  mar: 3,
  march: 3,
  apr: 4,
  april: 4,
  may: 5,
  jun: 6,
  june: 6,
  jul: 7,
  july: 7,
  aug: 8,
  august: 8,
  sep: 9,
  sept: 9,
  september: 9,
  oct: 10,
  october: 10,
  nov: 11,
  november: 11,
  dec: 12,
  december: 12,
};

export function toExcelColName(colIndex0: number): string {
  let n = colIndex0 + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || 'A';
}

export function toCellRef(rowIndex0: number, colIndex0: number): string {
  return `${toExcelColName(colIndex0)}${rowIndex0 + 1}`;
}

export function normalizeFactoryKey(raw: string): string {
  const clean = (raw || '').trim().toUpperCase().replace(/\s+/g, ' ');
  if (!clean) return '';
  const alexMatch = clean.match(/ALEX[\s_\-]*(\d{1,2})/);
  if (alexMatch?.[1]) {
    return `ALEX ${Number(alexMatch[1])}`;
  }
  return clean.replace(/[^A-Z0-9 ]/g, '').replace(/\s+/g, ' ').trim();
}

export function extractFactoryFromText(raw: string): string {
  const upper = (raw || '').toUpperCase().trim();
  if (!upper) return '';
  const alexMatch = upper.match(/\bALEX[\s_\-]*(\d{1,2})\b/);
  if (alexMatch?.[1]) {
    return `ALEX ${Number(alexMatch[1])}`;
  }
  const facLabel = raw.match(/\b(?:factory|unit|plant)\s*[:\-]?\s*([A-Za-z0-9\- ]{2,24})/i);
  if (facLabel?.[1]) {
    const val = facLabel[1].trim();
    if (!/^(summary|sheet|date|pg|dc|total|qty)$/i.test(val)) {
      return val.toUpperCase();
    }
  }
  return '';
}

export function extractPgFromText(raw: string): string {
  const clean = (raw || '').trim();
  if (!clean) return '';
  const pgMatch = clean.match(/\bPG\s*[#:\-_]?\s*([A-Z0-9\-]{3,16})\b/i);
  if (pgMatch?.[1]) {
    return `PG#${pgMatch[1].trim().toUpperCase()}`;
  }
  return '';
}

/**
 * Normalize DC# for matching while avoiding collisions across non-numeric identifiers.
 * Examples:
 * - "#0031" -> "31"
 * - "0031" -> "31"
 * - "DC-0031" -> "31"
 * - "DC 0031" -> "31"
 * - "A0031" -> "A0031" (preserves alpha prefix so distinct DCs never collide)
 */
export function normalizeDcKey(raw: string): string {
  const trimmed = (raw || '').trim().toUpperCase();
  if (!trimmed) return '';
  let core = trimmed
    .replace(/^(?:D\.?\s*C\.?|CHALLAN)\s*(?:NO\.?|NUM|#|:|\-|\s)*/i, '')
    .replace(/^#+/, '')
    .replace(/\s+/g, '');
  if (!core) {
    core = trimmed.replace(/[#\s]+/g, '');
  }
  if (/^\d+$/.test(core)) {
    return core.replace(/^0+/, '') || '0';
  }
  return core;
}

export function formatDcDisplay(raw: string): string {
  const clean = (raw || '').trim();
  if (!clean) return '';
  if (/^\d+$/.test(clean) && clean.length <= 4) {
    return `#${clean}`;
  }
  return clean;
}

export interface NormalizedDateInfo {
  rawDate: string;
  dateIso: string; // YYYY-MM-DD if year known, else ''
  monthDayKey: string; // MM-DD
  dateDisplay: string; // DD-MMM-YYYY or DD-MMM
  yearInferred: string;
  dateAmbiguous: boolean;
}

function formatDateDisplay(day: number, month: number, year?: number): string {
  const dd = String(day).padStart(2, '0');
  const mmm = MONTH_NAMES[month - 1] || 'Jan';
  return year ? `${dd}-${mmm}-${year}` : `${dd}-${mmm}`;
}

function isValidCalendarDate(year: number, month: number, day: number): boolean {
  if (month < 1 || month > 12 || day < 1 || day > 31) return false;
  const d = new Date(Date.UTC(year, month - 1, day));
  return (
    d.getUTCFullYear() === year &&
    d.getUTCMonth() === month - 1 &&
    d.getUTCDate() === day
  );
}

export function normalizeReconcileDate(
  rawCell: unknown,
  yearContext = ''
): NormalizedDateInfo {
  if (rawCell instanceof Date && !Number.isNaN(rawCell.getTime())) {
    const y = rawCell.getUTCFullYear();
    const m = rawCell.getUTCMonth() + 1;
    const d = rawCell.getUTCDate();
    return {
      rawDate: formatDateDisplay(d, m, y),
      dateIso: `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
      monthDayKey: `${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
      dateDisplay: formatDateDisplay(d, m, y),
      yearInferred: String(y),
      dateAmbiguous: false,
    };
  }

  // Excel serial date
  if (typeof rawCell === 'number' && Number.isFinite(rawCell) && rawCell >= 30000 && rawCell <= 65000) {
    const parsed = XLSX.SSF.parse_date_code(rawCell);
    if (parsed && parsed.y && parsed.m && parsed.d) {
      return {
        rawDate: formatDateDisplay(parsed.d, parsed.m, parsed.y),
        dateIso: `${parsed.y}-${String(parsed.m).padStart(2, '0')}-${String(parsed.d).padStart(2, '0')}`,
        monthDayKey: `${String(parsed.m).padStart(2, '0')}-${String(parsed.d).padStart(2, '0')}`,
        dateDisplay: formatDateDisplay(parsed.d, parsed.m, parsed.y),
        yearInferred: String(parsed.y),
        dateAmbiguous: false,
      };
    }
  }

  const raw = String(rawCell ?? '').replace(/\r?\n/g, ' ').trim();
  if (!raw) {
    return {
      rawDate: '',
      dateIso: '',
      monthDayKey: '',
      dateDisplay: '',
      yearInferred: '',
      dateAmbiguous: false,
    };
  }

  // Numeric string representing Excel serial
  if (/^\d{5}(\.\d+)?$/.test(raw)) {
    const serial = Number(raw);
    if (serial >= 30000 && serial <= 65000) {
      const parsed = XLSX.SSF.parse_date_code(serial);
      if (parsed && parsed.y && parsed.m && parsed.d) {
        return {
          rawDate: raw,
          dateIso: `${parsed.y}-${String(parsed.m).padStart(2, '0')}-${String(parsed.d).padStart(2, '0')}`,
          monthDayKey: `${String(parsed.m).padStart(2, '0')}-${String(parsed.d).padStart(2, '0')}`,
          dateDisplay: formatDateDisplay(parsed.d, parsed.m, parsed.y),
          yearInferred: String(parsed.y),
          dateAmbiguous: false,
        };
      }
    }
  }

  // ISO YYYY-MM-DD or YYYY/MM/DD
  const isoMatch = raw.match(/^(\d{4})[\-\/](\d{1,2})[\-\/](\d{1,2})$/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    const d = Number(isoMatch[3]);
    if (isValidCalendarDate(y, m, d)) {
      return {
        rawDate: raw,
        dateIso: `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
        monthDayKey: `${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
        dateDisplay: formatDateDisplay(d, m, y),
        yearInferred: String(y),
        dateAmbiguous: false,
      };
    }
  }

  // DD-MMM-YYYY or DD-MMM-YY or DD MMM YYYY
  const dmyText = raw.match(/^(\d{1,2})[\s\-\/]([A-Za-z]{3,9})(?:[\s\-\/,]+(\d{2,4}))?$/);
  if (dmyText) {
    const d = Number(dmyText[1]);
    const m = MONTH_INDEX_BY_ABBR[dmyText[2].toLowerCase()];
    if (m) {
      if (dmyText[3]) {
        const yRaw = Number(dmyText[3]);
        const y = yRaw < 100 ? 2000 + yRaw : yRaw;
        if (isValidCalendarDate(y, m, d)) {
          return {
            rawDate: raw,
            dateIso: `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
            monthDayKey: `${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
            dateDisplay: formatDateDisplay(d, m, y),
            yearInferred: String(y),
            dateAmbiguous: false,
          };
        }
      } else {
        const ctxYear = /^\d{4}$/.test(yearContext) ? Number(yearContext) : 0;
        const checkYear = ctxYear || 2024;
        if (isValidCalendarDate(checkYear, m, d)) {
          return {
            rawDate: raw,
            dateIso: ctxYear
              ? `${ctxYear}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`
              : '',
            monthDayKey: `${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
            dateDisplay: formatDateDisplay(d, m, ctxYear || undefined),
            yearInferred: ctxYear ? String(ctxYear) : '',
            dateAmbiguous: false,
          };
        }
      }
    }
  }

  // MMM-DD or MMM DD, YYYY
  const mdyText = raw.match(/^([A-Za-z]{3,9})[\s\-\/](\d{1,2})(?:[\s\-\/,]+(\d{2,4}))?$/);
  if (mdyText) {
    const m = MONTH_INDEX_BY_ABBR[mdyText[1].toLowerCase()];
    const d = Number(mdyText[2]);
    if (m) {
      if (mdyText[3]) {
        const yRaw = Number(mdyText[3]);
        const y = yRaw < 100 ? 2000 + yRaw : yRaw;
        if (isValidCalendarDate(y, m, d)) {
          return {
            rawDate: raw,
            dateIso: `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
            monthDayKey: `${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
            dateDisplay: formatDateDisplay(d, m, y),
            yearInferred: String(y),
            dateAmbiguous: false,
          };
        }
      } else {
        const ctxYear = /^\d{4}$/.test(yearContext) ? Number(yearContext) : 0;
        if (isValidCalendarDate(ctxYear || 2024, m, d)) {
          return {
            rawDate: raw,
            dateIso: ctxYear
              ? `${ctxYear}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`
              : '',
            monthDayKey: `${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
            dateDisplay: formatDateDisplay(d, m, ctxYear || undefined),
            yearInferred: ctxYear ? String(ctxYear) : '',
            dateAmbiguous: false,
          };
        }
      }
    }
  }

  // Numeric DD/MM/YYYY or DD-MM-YYYY or MM/DD/YYYY or DD/MM
  const slashMatch = raw.match(/^(\d{1,2})[\-\/\.](\d{1,2})(?:[\-\/\.](\d{2,4}))?$/);
  if (slashMatch) {
    const p1 = Number(slashMatch[1]);
    const p2 = Number(slashMatch[2]);
    let d = p1;
    let m = p2;
    let ambiguous = false;
    if (p1 > 12 && p2 <= 12) {
      d = p1;
      m = p2;
    } else if (p2 > 12 && p1 <= 12) {
      d = p2;
      m = p1;
    } else if (p1 <= 12 && p2 <= 12 && p1 !== p2) {
      // Factory sheets default to DD/MM, mark mild ambiguity only if invalid otherwise
      d = p1;
      m = p2;
    }
    if (slashMatch[3]) {
      const yRaw = Number(slashMatch[3]);
      const y = yRaw < 100 ? 2000 + yRaw : yRaw;
      if (isValidCalendarDate(y, m, d)) {
        return {
          rawDate: raw,
          dateIso: `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
          monthDayKey: `${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
          dateDisplay: formatDateDisplay(d, m, y),
          yearInferred: String(y),
          dateAmbiguous: ambiguous,
        };
      }
    } else {
      const ctxYear = /^\d{4}$/.test(yearContext) ? Number(yearContext) : 0;
      if (isValidCalendarDate(ctxYear || 2024, m, d)) {
        return {
          rawDate: raw,
          dateIso: ctxYear
            ? `${ctxYear}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`
            : '',
          monthDayKey: `${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
          dateDisplay: formatDateDisplay(d, m, ctxYear || undefined),
          yearInferred: ctxYear ? String(ctxYear) : '',
          dateAmbiguous: ambiguous,
        };
      }
    }
  }

  return {
    rawDate: raw,
    dateIso: '',
    monthDayKey: '',
    dateDisplay: raw,
    yearInferred: '',
    dateAmbiguous: true,
  };
}

function formatCellValue(cell: unknown, yearContext = ''): string {
  if (cell === null || cell === undefined) return '';
  if (cell instanceof Date && !Number.isNaN(cell.getTime())) {
    return normalizeReconcileDate(cell, yearContext).dateDisplay;
  }
  if (typeof cell === 'number') {
    if (!Number.isFinite(cell)) return '';
    return String(cell);
  }
  return String(cell).replace(/\r?\n/g, ' ').trim();
}

function parseQtyValue(raw: unknown): number {
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? Math.round(raw) : 0;
  }
  const clean = String(raw ?? '')
    .replace(/,/g, '')
    .replace(/\s+/g, '')
    .trim();
  if (!clean || clean === '-' || clean === '—') return 0;
  const num = Number(clean);
  if (!Number.isFinite(num)) return 0;
  return Math.round(num);
}

function hasNumericValue(raw: unknown): boolean {
  if (typeof raw === 'number') return Number.isFinite(raw);
  const clean = String(raw ?? '').replace(/,/g, '').trim();
  if (!clean) return false;
  return /^-?\d+(\.\d+)?$/.test(clean);
}

function isDcHeader(header: string): boolean {
  const norm = header.trim().toLowerCase().replace(/[^a-z0-9#\/]/g, '');
  if (!norm) return false;
  return (
    norm === 'dc' ||
    norm === 'dc#' ||
    norm === 'dcno' ||
    norm === 'dcnumber' ||
    norm === 'd/c' ||
    norm === 'd/c#' ||
    norm === 'd/cno' ||
    norm === 'challan' ||
    norm === 'challanno' ||
    norm === 'challan#'
  );
}

function isDateHeader(header: string): boolean {
  const norm = header.trim().toLowerCase().replace(/[^a-z0-9]/g, '');
  return (
    norm === 'date' ||
    norm === 'proddate' ||
    norm === 'productiondate' ||
    norm === 'dcdate' ||
    norm === 'entrydate' ||
    norm === 'cuttingdate' ||
    norm === 'inputdate' ||
    norm === 'deliverydate'
  );
}

function isFactoryHeader(header: string): boolean {
  const norm = header.trim().toLowerCase().replace(/[^a-z0-9]/g, '');
  return norm === 'factory' || norm === 'unit' || norm === 'plant' || norm === 'fac';
}

function isPgHeader(header: string): boolean {
  const norm = header.trim().toLowerCase().replace(/[^a-z0-9#]/g, '');
  return norm === 'pg' || norm === 'pg#' || norm === 'pgno' || norm === 'pgnumber' || norm === 'program';
}

function isTotalHeader(header: string): boolean {
  const norm = header.trim().toLowerCase().replace(/[^a-z0-9]/g, '');
  return (
    norm === 'total' ||
    norm === 'ttl' ||
    norm === 'totalqty' ||
    norm === 'ttlqty' ||
    norm === 'grandtotal' ||
    norm === 'sum' ||
    norm === 'pcs' ||
    norm === 'qty' ||
    norm === 'totalpcs'
  );
}

function isNonSizeHeader(header: string): boolean {
  const trimmed = header.trim();
  if (!trimmed) return true;
  if (
    isDcHeader(trimmed) ||
    isDateHeader(trimmed) ||
    isFactoryHeader(trimmed) ||
    isPgHeader(trimmed) ||
    isTotalHeader(trimmed)
  ) {
    return true;
  }
  const norm = trimmed.toLowerCase().replace(/[^a-z0-9]/g, '');
  return (
    norm === 'sl' ||
    norm === 'slno' ||
    norm === 'sr' ||
    norm === 'no' ||
    norm === 'po' ||
    norm === 'pono' ||
    norm === 'ponumber' ||
    norm === 'color' ||
    norm === 'colour' ||
    norm === 'style' ||
    norm === 'styleno' ||
    norm === 'buyer' ||
    norm === 'line' ||
    norm === 'lineno' ||
    norm === 'remark' ||
    norm === 'remarks' ||
    norm === 'note' ||
    norm === 'notes' ||
    norm === 'status' ||
    norm === 'confidence' ||
    norm === 'needsreview' ||
    norm === 'bundle' ||
    norm === 'bundles' ||
    norm === 'carton' ||
    norm === 'ctn'
  );
}

const SINGLE_SIZE_TOKEN = /^(?:XXS|XS|S|M|L|XL|XXL|XXXL|XXXXL|2XL|3XL|4XL|5XL|6XL|OS|ONESIZE|FREE|2T|3T|4T|5T|6T|3M|6M|9M|12M|18M|24M)$/i;

export function isLikelySizeColumnHeader(rawHeader: string): boolean {
  const trimmed = rawHeader.trim();
  if (!trimmed || isNonSizeHeader(trimmed)) return false;

  const cleaned = trimmed.replace(/^size\s*[:\-]?\s*/i, '').trim();
  if (!cleaned) return false;

  // Combo sizes like "XS-S", "M-L", "XL-XXL", "S/M", "M/L", "L/XL", "S/P", "M/M", "L/G"
  const compact = cleaned.toUpperCase().replace(/\s+/g, '');
  if (SINGLE_SIZE_TOKEN.test(compact)) return true;

  const parts = compact.split(/[\-\/&+]/).filter(Boolean);
  if (parts.length >= 2 && parts.length <= 3) {
    if (parts.every((p) => SINGLE_SIZE_TOKEN.test(p) || /^[PGX]{1,2}$/i.test(p) || /^\d{1,2}$/.test(p))) {
      return true;
    }
  }

  // Numeric apparel sizes (e.g., 26..48 waist or 2..24)
  if (/^\d{1,2}$/.test(compact)) {
    const n = Number(compact);
    return n >= 2 && n <= 60;
  }

  // Alphanumeric size tokens like "10-12Y", "6-9M", "S-R", "M-T", "L-L"
  if (/^(?:\d{1,2}(?:-\d{1,2})?[MYT]|(?:XXS|XS|S|M|L|XL|XXL|2XL|3XL)(?:[RTLS])?)$/i.test(compact)) {
    return true;
  }

  // Explicit "Size X" prefix
  if (/^size\s*[:\-]/i.test(trimmed)) return true;

  return false;
}

function cleanSizeHeaderLabel(raw: string): string {
  return raw
    .trim()
    .replace(/^size\s*[:\-]?\s*/i, '')
    .replace(/\s+/g, '')
    .toUpperCase();
}

function detectYearContextFromSheet(
  rawGrid: unknown[][],
  fileName: string,
  sheetName: string
): string {
  const fromNames = `${fileName} ${sheetName}`.match(/\b(202\d|203\d)\b/);
  if (fromNames?.[1]) return fromNames[1];

  const yearCounts = new Map<string, number>();
  for (let r = 0; r < Math.min(rawGrid.length, 60); r++) {
    const row = rawGrid[r] || [];
    for (let c = 0; c < row.length; c++) {
      const cell = row[c];
      if (cell instanceof Date && !Number.isNaN(cell.getTime())) {
        const y = String(cell.getUTCFullYear());
        yearCounts.set(y, (yearCounts.get(y) || 0) + 1);
      } else if (typeof cell === 'number' && cell >= 42000 && cell <= 55000) {
        const parsed = XLSX.SSF.parse_date_code(cell);
        if (parsed?.y) {
          const y = String(parsed.y);
          yearCounts.set(y, (yearCounts.get(y) || 0) + 1);
        }
      } else {
        const s = String(cell ?? '');
        const m = s.match(/\b(202\d|203\d)\b/);
        if (m?.[1]) {
          yearCounts.set(m[1], (yearCounts.get(m[1]) || 0) + 1);
        }
      }
    }
  }
  let bestYear = '';
  let bestCount = 0;
  for (const [y, cnt] of yearCounts.entries()) {
    if (cnt > bestCount) {
      bestYear = y;
      bestCount = cnt;
    }
  }
  return bestYear;
}

interface DetectedTableBlock {
  headerRowIndex: number;
  colStart: number;
  colEnd: number;
  dateCol: number;
  dcCol: number;
  factoryCol: number;
  pgCol: number;
  totalCol: number;
  sizeCols: Array<{ colIndex: number; sizeLabel: string }>;
}

function detectHeaderBlocksOnRow(
  rawRows: string[][],
  rowIdx: number,
  hiddenCols: Set<number> = new Set()
): DetectedTableBlock[] {
  const row = rawRows[rowIdx] || [];
  const nextRow = rawRows[rowIdx + 1] || [];
  const dcColCandidates: number[] = [];
  for (let c = 0; c < row.length; c++) {
    if (isDcHeader(row[c] || '')) {
      // If column is hidden AND contains no populated cells anywhere below, skip ghost hidden header
      if (hiddenCols.has(c)) {
        let hasVisibleOrData = false;
        for (let rCheck = rowIdx + 1; rCheck < Math.min(rawRows.length, rowIdx + 15); rCheck++) {
          if ((rawRows[rCheck]?.[c] || '').trim()) {
            hasVisibleOrData = true;
            break;
          }
        }
        if (!hasVisibleOrData) continue;
      }
      dcColCandidates.push(c);
    }
  }
  if (dcColCandidates.length === 0) return [];

  const blocks: DetectedTableBlock[] = [];
  for (let idx = 0; idx < dcColCandidates.length; idx++) {
    const dcCol = dcColCandidates[idx];
    const lastBlock = blocks.length > 0 ? blocks[blocks.length - 1] : undefined;
    const prevBlockEnd = lastBlock ? lastBlock.colEnd + 1 : 0;
    const nextDcCol = idx + 1 < dcColCandidates.length ? dcColCandidates[idx + 1] : row.length;

    // Scan left from dcCol for Date / Factory / PG columns belonging to this block
    let colStart = dcCol;
    let emptyLeft = 0;
    for (let c = dcCol - 1; c >= prevBlockEnd; c--) {
      const hdr = (row[c] || '').trim();
      if (!hdr) {
        emptyLeft++;
        if (emptyLeft >= 1) break;
        continue;
      }
      emptyLeft = 0;
      if (isTotalHeader(hdr) || isLikelySizeColumnHeader(hdr)) {
        // Likely belongs to previous block's right edge
        break;
      }
      if (
        isDateHeader(hdr) ||
        isFactoryHeader(hdr) ||
        isPgHeader(hdr) ||
        /^(sl|no|sr|style|color|po|line)/i.test(hdr)
      ) {
        colStart = c;
      } else {
        break;
      }
    }

    // Check if rowIdx + 1 is a 2-row sub-header (e.g., rowIdx has merged "Size" and rowIdx + 1 has "XS-S | M-L | XL-XXL")
    const nextRowDcCell = (nextRow[dcCol] || '').trim();
    const isSubHeaderCandidate =
      nextRow.length > 0 &&
      (!nextRowDcCell || isDcHeader(nextRowDcCell)) &&
      (() => {
        let subSizeHits = 0;
        for (let c = dcCol + 1; c < nextDcCol; c++) {
          const subHdr = (nextRow[c] || '').trim();
          if (subHdr && isLikelySizeColumnHeader(subHdr)) subSizeHits++;
        }
        return subSizeHits >= 2;
      })();

    const effectiveHeaderRowIdx = isSubHeaderCandidate ? rowIdx + 1 : rowIdx;
    const getHeaderText = (c: number): string => {
      const top = (row[c] || '').trim();
      const sub = isSubHeaderCandidate ? (nextRow[c] || '').trim() : '';
      if (sub && (!top || /^(size|sizes|size\s*wise|qty|quantity|breakdown)$/i.test(top) || isLikelySizeColumnHeader(sub))) {
        return sub;
      }
      return top || sub;
    };

    // Scan right from dcCol for Size columns & Total column
    let colEnd = dcCol;
    let dateCol = -1;
    let factoryCol = -1;
    let pgCol = -1;
    let totalCol = -1;
    const sizeCols: Array<{ colIndex: number; sizeLabel: string }> = [];

    for (let c = colStart; c < dcCol; c++) {
      const hdr = getHeaderText(c);
      if (dateCol < 0 && isDateHeader(hdr)) dateCol = c;
      if (factoryCol < 0 && isFactoryHeader(hdr)) factoryCol = c;
      if (pgCol < 0 && isPgHeader(hdr)) pgCol = c;
    }

    let seenSizeOrQty = false;
    let emptyRight = 0;
    for (let c = dcCol + 1; c < nextDcCol; c++) {
      const hdr = getHeaderText(c);
      if (!hdr) {
        emptyRight++;
        if (emptyRight >= 1 && seenSizeOrQty) break;
        if (emptyRight >= 2) break;
        continue;
      }
      emptyRight = 0;

      // Stop if this header clearly begins the next side-by-side block
      if (
        seenSizeOrQty &&
        (isDateHeader(hdr) || isFactoryHeader(hdr) || isPgHeader(hdr)) &&
        c + 1 < nextDcCol
      ) {
        break;
      }

      if (dateCol < 0 && isDateHeader(hdr)) {
        dateCol = c;
        colEnd = c;
        continue;
      }
      if (factoryCol < 0 && isFactoryHeader(hdr)) {
        factoryCol = c;
        colEnd = c;
        continue;
      }
      if (pgCol < 0 && isPgHeader(hdr)) {
        pgCol = c;
        colEnd = c;
        continue;
      }
      if (isTotalHeader(hdr)) {
        if (totalCol < 0) {
          totalCol = c;
          colEnd = c;
          seenSizeOrQty = true;
          continue;
        }
        break;
      }
      if (isLikelySizeColumnHeader(hdr)) {
        sizeCols.push({ colIndex: c, sizeLabel: cleanSizeHeaderLabel(hdr) });
        colEnd = c;
        seenSizeOrQty = true;
        continue;
      }
      if (isNonSizeHeader(hdr)) {
        // Metadata column inside table (e.g. Color/Style) before or after sizes
        if (!seenSizeOrQty && c - dcCol <= 3) {
          colEnd = c;
          continue;
        }
        // Trailing remarks after sizes/total
        if (/^(remark|note|status|confidence)/i.test(hdr)) {
          colEnd = c;
          break;
        }
        break;
      }

      // Unknown column inside size area: if next rows hold integers here and it is short (<= 10 chars), treat as custom size column
      if ((hdr.length <= 10 && !seenSizeOrQty) || (hdr.length <= 10 && totalCol < 0)) {
        let numericDataCount = 0;
        for (let rTest = effectiveHeaderRowIdx + 1; rTest < Math.min(rawRows.length, effectiveHeaderRowIdx + 8); rTest++) {
          if (hasNumericValue(rawRows[rTest]?.[c])) numericDataCount++;
        }
        if (numericDataCount > 0) {
          sizeCols.push({ colIndex: c, sizeLabel: cleanSizeHeaderLabel(hdr) });
          colEnd = c;
          seenSizeOrQty = true;
          continue;
        }
      }
      if (seenSizeOrQty) break;
    }

    if (sizeCols.length > 0 || totalCol >= 0) {
      blocks.push({
        headerRowIndex: effectiveHeaderRowIdx,
        colStart,
        colEnd,
        dateCol,
        dcCol,
        factoryCol,
        pgCol,
        totalCol,
        sizeCols,
      });
    }
  }

  return blocks;
}

function inferBlockContextAbove(
  rawRows: string[][],
  headerRowIdx: number,
  colStart: number,
  colEnd: number,
  fallbackFactory: string,
  fallbackPg: string
): { factoryName: string; pgNumber: string } {
  let factoryName = '';
  let pgNumber = '';

  for (let r = headerRowIdx - 1; r >= Math.max(0, headerRowIdx - 8); r--) {
    const row = rawRows[r] || [];
    // Check columns inside this block span first (narrowing avoids bleeding from side-by-side blocks)
    const spanText: string[] = [];
    for (let c = Math.max(0, colStart); c <= Math.min(row.length - 1, colEnd); c++) {
      const val = (row[c] || '').trim();
      if (val) spanText.push(val);
    }
    const joinedSpan = spanText.join(' ');
    if (joinedSpan) {
      if (!factoryName) {
        factoryName = extractFactoryFromText(joinedSpan);
      }
      if (!pgNumber) {
        pgNumber = extractPgFromText(joinedSpan);
      }
    }
    if (factoryName && pgNumber) break;
  }

  return {
    factoryName: factoryName || fallbackFactory,
    pgNumber: pgNumber || fallbackPg,
  };
}

function isSummaryFooterLabel(text: string): boolean {
  const norm = (text || '').trim().toLowerCase().replace(/[^a-z]/g, '');
  return (
    norm === 'total' ||
    norm === 'subtotal' ||
    norm === 'grandtotal' ||
    norm === 'gtotal' ||
    norm === 'ttl' ||
    norm === 'sum' ||
    norm === 'summary'
  );
}

const CELL_ADDR_RE = /^[A-Z]{1,3}\d{1,7}$/;
const MAX_SAFE_GRID_ROWS = 100_000;
const MAX_SAFE_GRID_COLS = 512;

function isCellDateFormatted(cell: XLSX.CellObject): boolean {
  if (cell.t === 'd') return true;
  if (cell.t !== 'n' || typeof cell.v !== 'number') return false;
  if (cell.z && typeof cell.z === 'string') {
    try {
      if (XLSX.SSF.is_date(cell.z)) return true;
    } catch {
      // ignore invalid format pattern
    }
  }
  if (typeof cell.w === 'string') {
    const w = cell.w.trim();
    if (
      w &&
      cell.v >= 25000 &&
      cell.v <= 65000 &&
      (/^\d{1,4}[\-\/\.]\d{1,2}[\-\/\.]\d{1,4}$/.test(w) ||
        /^\d{1,2}[\s\-\/][A-Za-z]{3,9}(?:[\s\-\/,]+\d{2,4})?$/.test(w) ||
        /^[A-Za-z]{3,9}[\s\-\/]\d{1,2}(?:[\s\-\/,]+\d{2,4})?$/.test(w))
    ) {
      return true;
    }
  }
  return false;
}

function excelSerialToUtcDate(serial: number, is1904: boolean): Date | null {
  try {
    const parsed = XLSX.SSF.parse_date_code(serial, { date1904: is1904 });
    if (parsed && parsed.y >= 1900 && parsed.m >= 1 && parsed.m <= 12 && parsed.d >= 1 && parsed.d <= 31) {
      return new Date(Date.UTC(parsed.y, parsed.m - 1, parsed.d));
    }
  } catch {
    // fallback below
  }
  return null;
}

function expandWorksheetGrid(
  ws: XLSX.WorkSheet,
  yearContextFallback = '',
  is1904 = false
): { rawGrid: unknown[][]; strRows: string[][]; yearContext: string; hiddenCols: Set<number> } {
  const hiddenCols = new Set<number>();
  if (Array.isArray(ws['!cols'])) {
    for (let c = 0; c < ws['!cols'].length; c++) {
      if (ws['!cols'][c]?.hidden) hiddenCols.add(c);
    }
  }

  // Scan populated cells directly so missing/shrunk/bloated Excel Online <dimension> refs never break parsing
  const populatedCells: Array<{ r: number; c: number; cell: XLSX.CellObject }> = [];
  let maxRow = -1;
  let maxCol = -1;

  for (const key of Object.keys(ws)) {
    if (key.startsWith('!') || !CELL_ADDR_RE.test(key)) continue;
    const cell = ws[key] as XLSX.CellObject | undefined;
    if (!cell) continue;
    const hasV = cell.v !== undefined && cell.v !== null && cell.v !== '';
    const hasW = typeof cell.w === 'string' && cell.w.trim() !== '';
    if (!hasV && !hasW) continue;

    let decoded: XLSX.CellAddress;
    try {
      decoded = XLSX.utils.decode_cell(key);
    } catch {
      continue;
    }
    if (
      decoded.r < 0 ||
      decoded.c < 0 ||
      decoded.r >= MAX_SAFE_GRID_ROWS ||
      decoded.c >= MAX_SAFE_GRID_COLS
    ) {
      continue;
    }
    if (decoded.r > maxRow) maxRow = decoded.r;
    if (decoded.c > maxCol) maxCol = decoded.c;
    populatedCells.push({ r: decoded.r, c: decoded.c, cell });
  }

  if (maxRow < 0 || maxCol < 0) {
    return { rawGrid: [], strRows: [], yearContext: yearContextFallback, hiddenCols };
  }

  const rowCount = maxRow + 1;
  const colCount = maxCol + 1;

  const rawGrid: unknown[][] = Array.from({ length: rowCount }, () =>
    new Array<unknown>(colCount).fill('')
  );
  const strRows: string[][] = Array.from({ length: rowCount }, () =>
    new Array<string>(colCount).fill('')
  );

  for (const { r, c, cell } of populatedCells) {
    if (cell.t === 'e') {
      rawGrid[r][c] = '';
      strRows[r][c] = typeof cell.w === 'string' ? cell.w.trim() : '';
      continue;
    }

    if (isCellDateFormatted(cell)) {
      let dt: Date | null = null;
      if (cell.v instanceof Date && !Number.isNaN(cell.v.getTime())) {
        dt = cell.v;
      } else if (typeof cell.v === 'number') {
        dt = excelSerialToUtcDate(cell.v, is1904);
      } else if (typeof cell.v === 'string') {
        const parsed = normalizeReconcileDate(cell.v, yearContextFallback);
        if (parsed.dateIso) {
          const [yy, mm, dd] = parsed.dateIso.split('-').map(Number);
          dt = new Date(Date.UTC(yy, mm - 1, dd));
        }
      }

      if (dt) {
        rawGrid[r][c] = dt;
        strRows[r][c] = normalizeReconcileDate(dt).dateDisplay;
      } else {
        const fallbackText =
          typeof cell.w === 'string' && cell.w.trim()
            ? cell.w.trim()
            : String(cell.v ?? '').trim();
        rawGrid[r][c] = fallbackText;
        strRows[r][c] = fallbackText;
      }
      continue;
    }

    if (cell.t === 'n' && typeof cell.v === 'number') {
      rawGrid[r][c] = Number.isFinite(cell.v) ? cell.v : '';
      const wText = typeof cell.w === 'string' ? cell.w.replace(/\r?\n/g, ' ').trim() : '';
      strRows[r][c] = wText || (Number.isFinite(cell.v) ? String(cell.v) : '');
      continue;
    }

    const text = String(cell.v ?? cell.w ?? '')
      .replace(/\r?\n/g, ' ')
      .trim();
    rawGrid[r][c] = text;
    strRows[r][c] = text;
  }

  // Expand Excel merged cells safely across clamped populated bounds (ignores Excel Online XFD/1048576 overflows)
  const merges = Array.isArray(ws['!merges']) ? ws['!merges'] : [];
  for (const merge of merges) {
    if (!merge || !merge.s || !merge.e) continue;
    const sr = Math.max(0, merge.s.r);
    const sc = Math.max(0, merge.s.c);
    const er = Math.min(maxRow, merge.e.r);
    const ec = Math.min(maxCol, merge.e.c);
    if (sr > maxRow || sc > maxCol || er < sr || ec < sc) continue;

    const topLeftRaw = rawGrid[sr]?.[sc];
    const topLeftStr = strRows[sr]?.[sc] || '';
    if ((topLeftRaw === undefined || topLeftRaw === null || topLeftRaw === '') && !topLeftStr) {
      continue;
    }

    for (let r = sr; r <= er; r++) {
      for (let c = sc; c <= ec; c++) {
        if (rawGrid[r][c] === undefined || rawGrid[r][c] === null || rawGrid[r][c] === '') {
          rawGrid[r][c] = topLeftRaw;
        }
        if (!strRows[r][c] && topLeftStr) {
          strRows[r][c] = topLeftStr;
        }
      }
    }
  }

  const detectedYear =
    detectYearContextFromSheet(rawGrid, '', '') || yearContextFallback;

  // Re-format any Date strings that lacked year context using the detected sheet year
  if (detectedYear) {
    for (let r = 0; r < rowCount; r++) {
      for (let c = 0; c < colCount; c++) {
        if (rawGrid[r][c] instanceof Date) {
          strRows[r][c] = normalizeReconcileDate(rawGrid[r][c], detectedYear).dateDisplay;
        }
      }
    }
  }

  return { rawGrid, strRows, yearContext: detectedYear, hiddenCols };
}

function readWorkbookSafe(buffer: ArrayBuffer): XLSX.WorkBook {
  return XLSX.read(new Uint8Array(buffer), {
    type: 'array',
    cellDates: false,
    cellNF: true,
    cellFormula: false,
    cellHTML: false,
    cellStyles: false,
    bookVBA: false,
  });
}

function formatNumberWithExcelMask(val: number, numFmt?: string): string {
  if (!Number.isFinite(val)) return '';
  if (numFmt && /^0+$/.test(numFmt.trim()) && Number.isInteger(val) && val >= 0) {
    return String(val).padStart(numFmt.trim().length, '0');
  }
  return String(val);
}

function extractExcelJsCellTextAndMeta(value: ExcelJS.CellValue): {
  raw: unknown;
  type: XLSX.ExcelDataType;
  text: string;
} {
  if (value === null || value === undefined) {
    return { raw: '', type: 's', text: '' };
  }
  if (value instanceof Date) {
    return { raw: value, type: 'd', text: normalizeReconcileDate(value).dateDisplay };
  }
  if (typeof value === 'number') {
    return { raw: value, type: 'n', text: Number.isFinite(value) ? String(value) : '' };
  }
  if (typeof value === 'boolean') {
    return { raw: value, type: 'b', text: value ? 'TRUE' : 'FALSE' };
  }
  if (typeof value === 'string') {
    const t = value.replace(/\r?\n/g, ' ').trim();
    return { raw: t, type: 's', text: t };
  }
  if (typeof value === 'object') {
    if ('error' in value) {
      return { raw: '', type: 'e', text: '' };
    }
    if ('result' in value) {
      return extractExcelJsCellTextAndMeta((value as ExcelJS.CellFormulaValue).result ?? '');
    }
    if ('richText' in value && Array.isArray((value as ExcelJS.CellRichTextValue).richText)) {
      const joined = (value as ExcelJS.CellRichTextValue).richText
        .map((r) => r.text || '')
        .join('')
        .replace(/\r?\n/g, ' ')
        .trim();
      return { raw: joined, type: 's', text: joined };
    }
    if ('text' in value) {
      const t = String((value as ExcelJS.CellHyperlinkValue).text || '')
        .replace(/\r?\n/g, ' ')
        .trim();
      return { raw: t, type: 's', text: t };
    }
  }
  const s = String(value).replace(/\r?\n/g, ' ').trim();
  return { raw: s, type: 's', text: s };
}

async function readWorkbookWithExcelJsFallback(buffer: ArrayBuffer): Promise<XLSX.WorkBook> {
  const ejWb = new ExcelJS.Workbook();
  await ejWb.xlsx.load(buffer);

  const SheetNames: string[] = [];
  const Sheets: Record<string, XLSX.WorkSheet> = {};
  const is1904 = Boolean(ejWb.properties?.date1904);

  for (const ejWs of ejWb.worksheets) {
    const name = ejWs.name || `Sheet${SheetNames.length + 1}`;
    SheetNames.push(name);

    const wsObj: XLSX.WorkSheet = {};
    const merges: XLSX.Range[] = [];

    const rawMerges = ejWs.model?.merges;
    if (Array.isArray(rawMerges)) {
      for (const mRef of rawMerges) {
        if (typeof mRef !== 'string') continue;
        try {
          merges.push(XLSX.utils.decode_range(mRef));
        } catch {
          // ignore malformed merge ref
        }
      }
    }
    if (merges.length > 0) wsObj['!merges'] = merges;

    const colsMeta: XLSX.ColInfo[] = [];
    if (Array.isArray(ejWs.columns)) {
      for (let c = 0; c < ejWs.columns.length; c++) {
        colsMeta[c] = { hidden: Boolean(ejWs.columns[c]?.hidden) };
      }
    }
    if (colsMeta.length > 0) wsObj['!cols'] = colsMeta;

    ejWs.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber > MAX_SAFE_GRID_ROWS) return;
      row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
        if (colNumber > MAX_SAFE_GRID_COLS) return;
        const addr = XLSX.utils.encode_cell({ r: rowNumber - 1, c: colNumber - 1 });
        const meta = extractExcelJsCellTextAndMeta(cell.value);
        const numFmt = typeof cell.numFmt === 'string' ? cell.numFmt : undefined;
        let w = meta.text;
        if (meta.type === 'n' && typeof meta.raw === 'number') {
          w = formatNumberWithExcelMask(meta.raw, numFmt);
        }
        wsObj[addr] = {
          t: meta.type,
          v: meta.raw as string | number | boolean | Date,
          w,
          z: numFmt,
        };
      });
    });

    Sheets[name] = wsObj;
  }

  return {
    SheetNames,
    Sheets,
    Workbook: {
      WBProps: {
        date1904: is1904,
      },
    },
  };
}

function parseFactoryDcSummaryFromWorkbookObj(
  wb: XLSX.WorkBook,
  fileName: string,
  fileId: string
): FactoryDcWorkbook {
  const inferredFactory = inferFactoryNameFromFileName(fileName);
  const workbookYearMatch = fileName.match(/\b(202\d|203\d)\b/);
  const workbookYearHint = workbookYearMatch?.[1] || '';
  const is1904 = Boolean(wb.Workbook?.WBProps?.date1904);

  const sheets: FactoryDcSheetTab[] = [];
  const allSections: FactoryDcSection[] = [];
  const allRows: FactoryDcRow[] = [];
  const sizeColumnSet = new Set<string>();
  let detectedYear = workbookYearHint;

  for (const sheetName of wb.SheetNames || []) {
    const ws = wb.Sheets?.[sheetName];
    if (!ws || ws['!type'] === 'chart') continue;

    const { rawGrid, strRows, yearContext, hiddenCols } = expandWorksheetGrid(
      ws,
      workbookYearHint,
      is1904
    );
    if (strRows.length === 0) continue;

    const sheetYear = yearContext || workbookYearHint;
    if (!detectedYear && sheetYear) detectedYear = sheetYear;

    const sheetFactoryFallback = extractFactoryFromText(sheetName) || inferredFactory;
    const sheetPgFallback = extractPgFromSheetName(sheetName);

    // Collect all header blocks across every row (deduplicating when 2-row merged header advances to row+1)
    const allBlocks: DetectedTableBlock[] = [];
    const seenBlockKeys = new Set<string>();
    for (let r = 0; r < strRows.length; r++) {
      const rowBlocks = detectHeaderBlocksOnRow(strRows, r, hiddenCols);
      for (const blk of rowBlocks) {
        const blkKey = `${blk.headerRowIndex}::${blk.dcCol}`;
        if (!seenBlockKeys.has(blkKey)) {
          seenBlockKeys.add(blkKey);
          allBlocks.push(blk);
        }
      }
    }

    const sheetSections: FactoryDcSection[] = [];
    const sheetRows: FactoryDcRow[] = [];

    for (let bIdx = 0; bIdx < allBlocks.length; bIdx++) {
      const block = allBlocks[bIdx];
      const blockId = `${fileId}::${sheetName}::r${block.headerRowIndex}_c${block.colStart}`;

      // Find endRowIndex: stop right before the next block whose column span overlaps this block
      let endRowIndex = strRows.length - 1;
      for (let otherIdx = bIdx + 1; otherIdx < allBlocks.length; otherIdx++) {
        const other = allBlocks[otherIdx];
        if (other.headerRowIndex <= block.headerRowIndex) continue;
        const overlaps =
          other.colStart <= block.colEnd && other.colEnd >= block.colStart;
        if (overlaps) {
          endRowIndex = Math.min(endRowIndex, other.headerRowIndex - 1);
          break;
        }
      }

      const initialCtx = inferBlockContextAbove(
        strRows,
        block.headerRowIndex,
        block.colStart,
        block.colEnd,
        sheetFactoryFallback,
        sheetPgFallback
      );

      let activeFactory = initialCtx.factoryName || sheetFactoryFallback || 'Factory';
      let activePg = initialCtx.pgNumber || sheetPgFallback || '';
      let activeDateInfo: NormalizedDateInfo | null = null;

      // Track section slices within a single table if inline PG#/Factory banner rows appear inside
      const sectionKeyToSection = new Map<string, FactoryDcSection>();

      const getOrCreateSection = (facName: string, pgNum: string): FactoryDcSection => {
        const facNorm = normalizeFactoryKey(facName) || facName.toUpperCase();
        const pgNorm = normalizePgKey(pgNum);
        const key = `${facNorm}::${pgNorm}`;
        let sec = sectionKeyToSection.get(key);
        if (!sec) {
          sec = {
            blockId: `${blockId}::${facNorm}_${pgNorm || 'NOPG'}`,
            fileId,
            fileName,
            sheetName,
            factoryName: facName,
            factoryNormalized: facNorm,
            pgNumber: pgNum || 'Unspecified PG#',
            pgNormalized: pgNorm,
            headerRowIndex: block.headerRowIndex,
            colStart: block.colStart,
            colEnd: block.colEnd,
            sizeColumns: block.sizeCols.map((s) => s.sizeLabel),
            rowCount: 0,
            totalQty: 0,
            yearContext: sheetYear,
          };
          sectionKeyToSection.set(key, sec);
          sheetSections.push(sec);
        }
        return sec;
      };

      for (let r = block.headerRowIndex + 1; r <= endRowIndex; r++) {
        const strRow = strRows[r] || [];
        const rawRow = rawGrid[r] || [];

        const rawDcStr = (strRow[block.dcCol] || '').trim();
        const rawDateCell = block.dateCol >= 0 ? rawRow[block.dateCol] : '';
        const rawDateStr = block.dateCol >= 0 ? (strRow[block.dateCol] || '').trim() : '';

        // Check if this row is an inline Factory/PG# sub-banner or footer total
        if (isSummaryFooterLabel(rawDcStr) || isSummaryFooterLabel(rawDateStr)) {
          continue;
        }

        // Check span text when DC cell is empty (e.g., inline PG# section divider or blank row)
        if (!rawDcStr) {
          const spanJoined = strRow
            .slice(block.colStart, block.colEnd + 1)
            .filter(Boolean)
            .join(' ');
          if (spanJoined) {
            const inlineFac = extractFactoryFromText(spanJoined);
            const inlinePg = extractPgFromText(spanJoined);
            const hasAnySizeQty = block.sizeCols.some(
              (sc) => parseQtyValue(rawRow[sc.colIndex]) > 0
            );
            if (!hasAnySizeQty && (inlineFac || inlinePg)) {
              if (inlineFac) activeFactory = inlineFac;
              if (inlinePg) activePg = inlinePg;
              activeDateInfo = null;
            }
          }
          continue;
        }

        // Skip repeated header text inside data
        if (isDcHeader(rawDcStr)) continue;

        const rowFactoryRaw = block.factoryCol >= 0 ? (strRow[block.factoryCol] || '').trim() : '';
        const rowPgRaw = block.pgCol >= 0 ? (strRow[block.pgCol] || '').trim() : '';

        const rowFactory =
          extractFactoryFromText(rowFactoryRaw) ||
          rowFactoryRaw.toUpperCase() ||
          activeFactory;
        const rowPg =
          extractPgFromText(rowPgRaw) ||
          (rowPgRaw ? `PG#${normalizePgKey(rowPgRaw)}` : activePg);

        if (rowFactory) activeFactory = rowFactory;
        if (rowPg) activePg = rowPg;

        let dateInfo = normalizeReconcileDate(rawDateCell, sheetYear);
        if (dateInfo.dateDisplay) {
          activeDateInfo = dateInfo;
        } else if (activeDateInfo) {
          dateInfo = activeDateInfo;
        }

        const sizeQtys: Record<string, number> = {};
        const sizeCellRefs: Record<string, string> = {};
        const detectedSizes: string[] = [];
        let computedTotal = 0;

        for (const sc of block.sizeCols) {
          if (BLOCKED_PROTO_KEYS.has(sc.sizeLabel)) continue;
          const qty = parseQtyValue(rawRow[sc.colIndex]);
          sizeQtys[sc.sizeLabel] = qty;
          sizeCellRefs[sc.sizeLabel] = toCellRef(r, sc.colIndex);
          detectedSizes.push(sc.sizeLabel);
          sizeColumnSet.add(sc.sizeLabel);
          computedTotal += qty;
        }

        const reportedTotal =
          block.totalCol >= 0 && hasNumericValue(rawRow[block.totalCol])
            ? parseQtyValue(rawRow[block.totalCol])
            : null;

        // If a sheet had NO separate size columns and only a Total column, ignore? No, keep computedTotal = reportedTotal
        if (block.sizeCols.length === 0 && reportedTotal !== null) {
          computedTotal = reportedTotal;
        }

        const dcNormalized = normalizeDcKey(rawDcStr);
        if (!dcNormalized) continue;

        const section = getOrCreateSection(activeFactory, activePg);
        section.rowCount += 1;
        section.totalQty += computedTotal;

        const parsedRow: FactoryDcRow = {
          id: `${section.blockId}::r${r}`,
          fileId,
          fileName,
          sheetName,
          blockId: section.blockId,
          factoryName: section.factoryName,
          factoryNormalized: section.factoryNormalized,
          pgNumber: section.pgNumber,
          pgNormalized: section.pgNormalized,
          dcNumber: rawDcStr,
          dcNormalized,
          rawDate: dateInfo.rawDate,
          dateIso: dateInfo.dateIso,
          monthDayKey: dateInfo.monthDayKey,
          dateDisplay: dateInfo.dateDisplay,
          dateYearInferred: dateInfo.yearInferred,
          dateAmbiguous: dateInfo.dateAmbiguous,
          rawRowIndex: r,
          rowNumber: r + 1,
          dcCellRef: toCellRef(r, block.dcCol),
          dateCellRef: block.dateCol >= 0 ? toCellRef(r, block.dateCol) : '',
          totalCellRef: block.totalCol >= 0 ? toCellRef(r, block.totalCol) : '',
          sizeCellRefs,
          sizeQtys,
          detectedSizes,
          reportedTotal,
          computedTotal,
        };

        sheetRows.push(parsedRow);
        allRows.push(parsedRow);
      }
    }

    allSections.push(...sheetSections);
    sheets.push({
      sheetName,
      rawRows: strRows,
      sections: sheetSections,
      rows: sheetRows,
    });
  }

  return {
    id: fileId,
    fileName,
    inferredFactory,
    yearHint: detectedYear,
    sheets,
    sections: allSections,
    rows: allRows,
    sizeColumns: Array.from(sizeColumnSet),
    totalRows: allRows.length,
    totalQty: allRows.reduce((s, r) => s + r.computedTotal, 0),
  };
}

export function parseFactoryDcSummaryWorkbookBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  fileId: string
): FactoryDcWorkbook {
  const wb = readWorkbookSafe(buffer);
  return parseFactoryDcSummaryFromWorkbookObj(wb, fileName, fileId);
}

export async function parseFactoryDcSummaryWorkbookBufferAsync(
  buffer: ArrayBuffer,
  fileName: string,
  fileId: string
): Promise<FactoryDcWorkbook> {
  const isXlsxLike = /\.xlsx$/i.test(fileName.trim());
  let primary: FactoryDcWorkbook | null = null;
  let primaryError: unknown = null;

  try {
    primary = parseFactoryDcSummaryWorkbookBuffer(buffer, fileName, fileId);
    if (primary.rows.length > 0 || !isXlsxLike) {
      return primary;
    }
  } catch (err) {
    primaryError = err;
    if (!isXlsxLike) throw err;
  }

  // Fallback to ExcelJS for Excel Online / SharePoint workbooks that use non-standard OOXML structures
  try {
    const fallbackWb = await readWorkbookWithExcelJsFallback(buffer);
    const fallbackParsed = parseFactoryDcSummaryFromWorkbookObj(fallbackWb, fileName, fileId);
    if (fallbackParsed.rows.length > 0 || !primary) {
      return fallbackParsed;
    }
    return primary;
  } catch (fallbackErr) {
    if (primary) return primary;
    throw (primaryError instanceof Error ? primaryError : fallbackErr);
  }
}

function mapParsedWorkbookToSourceRecords(
  parsed: FactoryDcWorkbook,
  fileName: string,
  fileId: string
): { records: SourceDcRecord[]; sizeColumns: string[]; yearHint: string } {
  const records: SourceDcRecord[] = parsed.rows.map((row, idx) => {
    const cellRefs: Record<string, string> = {
      dc: row.dcCellRef,
      ...(row.dateCellRef ? { date: row.dateCellRef } : {}),
      ...(row.totalCellRef ? { total: row.totalCellRef } : {}),
      ...row.sizeCellRefs,
    };
    return {
      id: `${fileId}::src_${idx}_${row.dcNormalized}`,
      sourceType: 'excel',
      sourceLabel: `${fileName} · ${row.sheetName} · R${row.rowNumber}`,
      sheetName: row.sheetName,
      rowNumber: row.rowNumber,
      cellRefs,
      factoryName: row.factoryName === parsed.inferredFactory && !extractFactoryFromText(fileName)
        ? ''
        : row.factoryName,
      factoryNormalized:
        row.factoryName === parsed.inferredFactory && !extractFactoryFromText(fileName)
          ? ''
          : row.factoryNormalized,
      pgNumber: row.pgNumber === 'Unspecified PG#' ? '' : row.pgNumber,
      pgNormalized: row.pgNormalized,
      dcNumber: row.dcNumber,
      dcNormalized: row.dcNormalized,
      rawDate: row.rawDate,
      dateIso: row.dateIso,
      monthDayKey: row.monthDayKey,
      dateDisplay: row.dateDisplay,
      dateAmbiguous: row.dateAmbiguous,
      sizeQtys: { ...row.sizeQtys },
      computedTotal: row.computedTotal,
      confidence: 'high' as OcrConfidence,
      needsReview: false,
    };
  });

  // Preserve explicit Factory column if found in the sheet even if filename didn't have ALEX
  for (let i = 0; i < records.length; i++) {
    const srcRow = parsed.rows[i];
    if (srcRow && srcRow.factoryName && srcRow.factoryName !== 'Factory') {
      const fromFile = parsed.inferredFactory;
      if (srcRow.factoryName !== fromFile || extractFactoryFromText(srcRow.factoryName)) {
        records[i].factoryName = srcRow.factoryName;
        records[i].factoryNormalized = srcRow.factoryNormalized;
      }
    }
  }

  return {
    records,
    sizeColumns: parsed.sizeColumns,
    yearHint: parsed.yearHint,
  };
}

export function parseSourceDcWorkbookBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  fileId: string
): { records: SourceDcRecord[]; sizeColumns: string[]; yearHint: string } {
  const parsed = parseFactoryDcSummaryWorkbookBuffer(buffer, fileName, fileId);
  return mapParsedWorkbookToSourceRecords(parsed, fileName, fileId);
}

export async function parseSourceDcWorkbookBufferAsync(
  buffer: ArrayBuffer,
  fileName: string,
  fileId: string
): Promise<{ records: SourceDcRecord[]; sizeColumns: string[]; yearHint: string }> {
  const parsed = await parseFactoryDcSummaryWorkbookBufferAsync(buffer, fileName, fileId);
  return mapParsedWorkbookToSourceRecords(parsed, fileName, fileId);
}

function normalizeSizeTokenForSuggest(raw: string): string {
  return raw
    .trim()
    .toUpperCase()
    .replace(/[\/\\_+\s]+/g, '-')
    .replace(/\-+/g, '-');
}

export function suggestSizeMappings(
  factorySizes: string[],
  sourceSizes: string[],
  existingMappings: SizeMappingEntry[] = []
): SizeMappingEntry[] {
  const existingBySource = new Map(
    existingMappings.map((m) => [m.sourceSize, m])
  );
  const factoryExactMap = new Map<string, string>();
  const factoryLooseMap = new Map<string, string>();

  for (const fSize of factorySizes) {
    factoryExactMap.set(fSize.trim().toUpperCase(), fSize);
    factoryLooseMap.set(normalizeSizeTokenForSuggest(fSize), fSize);
  }

  return sourceSizes.map((sSize) => {
    const prev = existingBySource.get(sSize);
    if (prev && prev.confirmed && (prev.factorySize === null || factorySizes.includes(prev.factorySize))) {
      return prev;
    }

    const sUpper = sSize.trim().toUpperCase();
    const exactMatch = factoryExactMap.get(sUpper);
    if (exactMatch) {
      return {
        sourceSize: sSize,
        factorySize: exactMatch,
        autoMatched: true,
        confirmed: true,
        matchKind: 'exact',
      };
    }

    const sLoose = normalizeSizeTokenForSuggest(sSize);
    const looseMatch = factoryLooseMap.get(sLoose);
    if (looseMatch) {
      // Separator differed (e.g. "M/L" vs "M-L") — suggest but require explicit user confirmation!
      return {
        sourceSize: sSize,
        factorySize: looseMatch,
        autoMatched: true,
        confirmed: false,
        matchKind: 'normalized',
      };
    }

    return {
      sourceSize: sSize,
      factorySize: null,
      autoMatched: false,
      confirmed: false,
      matchKind: 'unmapped',
    };
  });
}

function compareReconcileDates(
  factoryRows: FactoryDcRow[],
  sourceRows: SourceDcRecord[]
): {
  factoryDateDisplay: string;
  factoryDateIso: string;
  sourceDateDisplay: string;
  sourceDateIso: string;
  dateMatch: boolean;
} {
  const fFirst = factoryRows[0];
  const sFirst = sourceRows[0];

  const fDisplay = Array.from(
    new Set(factoryRows.map((r) => r.dateDisplay).filter(Boolean))
  ).join(' / ');
  const sDisplay = Array.from(
    new Set(sourceRows.map((r) => r.dateDisplay).filter(Boolean))
  ).join(' / ');
  const fIso = fFirst?.dateIso || '';
  const sIso = sFirst?.dateIso || '';

  if (!fFirst || !sFirst) {
    return {
      factoryDateDisplay: fDisplay,
      factoryDateIso: fIso,
      sourceDateDisplay: sDisplay,
      sourceDateIso: sIso,
      dateMatch: true, // Missing DC handled separately as MISSING
    };
  }

  // If factory rows themselves have conflicting dates on a duplicate DC, flag mismatch
  const distinctFactoryDates = new Set(
    factoryRows.map((r) => r.dateIso || r.monthDayKey || r.dateDisplay).filter(Boolean)
  );
  const distinctSourceDates = new Set(
    sourceRows.map((r) => r.dateIso || r.monthDayKey || r.dateDisplay).filter(Boolean)
  );
  if (distinctFactoryDates.size > 1 || distinctSourceDates.size > 1) {
    return {
      factoryDateDisplay: fDisplay,
      factoryDateIso: fIso,
      sourceDateDisplay: sDisplay,
      sourceDateIso: sIso,
      dateMatch: false,
    };
  }

  if (fFirst.dateAmbiguous || sFirst.dateAmbiguous) {
    return {
      factoryDateDisplay: fDisplay,
      factoryDateIso: fIso,
      sourceDateDisplay: sDisplay,
      sourceDateIso: sIso,
      dateMatch: false,
    };
  }

  if (!fDisplay && !sDisplay) {
    return {
      factoryDateDisplay: '',
      factoryDateIso: '',
      sourceDateDisplay: '',
      sourceDateIso: '',
      dateMatch: true,
    };
  }

  if (!fDisplay || !sDisplay) {
    return {
      factoryDateDisplay: fDisplay,
      factoryDateIso: fIso,
      sourceDateDisplay: sDisplay,
      sourceDateIso: sIso,
      dateMatch: false,
    };
  }

  if (fIso && sIso) {
    return {
      factoryDateDisplay: fDisplay,
      factoryDateIso: fIso,
      sourceDateDisplay: sDisplay,
      sourceDateIso: sIso,
      dateMatch: fIso === sIso,
    };
  }

  if (fFirst.monthDayKey && sFirst.monthDayKey) {
    return {
      factoryDateDisplay: fDisplay,
      factoryDateIso: fIso,
      sourceDateDisplay: sDisplay,
      sourceDateIso: sIso,
      dateMatch: fFirst.monthDayKey === sFirst.monthDayKey,
    };
  }

  return {
    factoryDateDisplay: fDisplay,
    factoryDateIso: fIso,
    sourceDateDisplay: sDisplay,
    sourceDateIso: sIso,
    dateMatch: fDisplay.toLowerCase() === sDisplay.toLowerCase(),
  };
}

export interface RunDcReconciliationOptions {
  selectedBlockIds?: string[]; // empty = all blocks
  sizeMappings?: SizeMappingEntry[];
  defaultFactoryName?: string;
  defaultPgNumber?: string;
}

export function runDcSizeReconciliation(
  workbooks: FactoryDcWorkbook[],
  sourceRecords: SourceDcRecord[],
  options: RunDcReconciliationOptions = {}
): DcReconciliationResult {
  const blockFilter =
    options.selectedBlockIds && options.selectedBlockIds.length > 0
      ? new Set(options.selectedBlockIds)
      : null;

  const factoryRows = workbooks.flatMap((wb) =>
    wb.rows.filter((r) => !blockFilter || blockFilter.has(r.blockId))
  );

  // Determine unique fallback factory/PG if source omitted them
  const distinctFactoryNames = Array.from(
    new Set(factoryRows.map((r) => r.factoryName).filter(Boolean))
  );
  const distinctPgs = Array.from(
    new Set(
      factoryRows
        .map((r) => r.pgNumber)
        .filter((pg) => pg && pg !== 'Unspecified PG#')
    )
  );

  const fallbackFactory =
    options.defaultFactoryName ||
    (distinctFactoryNames.length === 1 ? distinctFactoryNames[0] : '');
  const fallbackPg =
    options.defaultPgNumber || (distinctPgs.length === 1 ? distinctPgs[0] : '');

  // Normalize source records with optional single-scope fallbacks
  const normalizedSources = sourceRecords.map((src) => {
    const resolvedFactory = src.factoryName.trim() || fallbackFactory || 'Unspecified Factory';
    const resolvedPg = src.pgNumber.trim() || fallbackPg || 'Unspecified PG#';
    return {
      ...src,
      factoryName: resolvedFactory,
      factoryNormalized:
        normalizeFactoryKey(resolvedFactory) || resolvedFactory.toUpperCase(),
      pgNumber: resolvedPg,
      pgNormalized: normalizePgKey(resolvedPg),
      dcNormalized: src.dcNormalized || normalizeDcKey(src.dcNumber),
    };
  });

  // Collect size column inventories
  const factorySizeList: string[] = [];
  const factorySizeSet = new Set<string>();
  for (const r of factoryRows) {
    for (const s of Object.keys(r.sizeQtys)) {
      if (!factorySizeSet.has(s)) {
        factorySizeSet.add(s);
        factorySizeList.push(s);
      }
    }
  }

  const sourceSizeList: string[] = [];
  const sourceSizeSet = new Set<string>();
  for (const r of normalizedSources) {
    for (const s of Object.keys(r.sizeQtys)) {
      if (!sourceSizeSet.has(s)) {
        sourceSizeSet.add(s);
        sourceSizeList.push(s);
      }
    }
  }

  const sizeMappings = suggestSizeMappings(
    factorySizeList,
    sourceSizeList,
    options.sizeMappings || []
  );

  const sourceToCanonicalSize = new Map<string, string>();
  const canonicalToSourceLabels = new Map<string, string[]>();
  const unmappedSourceSizes: string[] = [];

  for (const m of sizeMappings) {
    if (m.factorySize && m.confirmed) {
      sourceToCanonicalSize.set(m.sourceSize, m.factorySize);
      const arr = canonicalToSourceLabels.get(m.factorySize) || [];
      arr.push(m.sourceSize);
      canonicalToSourceLabels.set(m.factorySize, arr);
    } else {
      sourceToCanonicalSize.set(m.sourceSize, m.sourceSize);
      const arr = canonicalToSourceLabels.get(m.sourceSize) || [];
      arr.push(m.sourceSize);
      canonicalToSourceLabels.set(m.sourceSize, arr);
      if (factorySizeList.length > 0) {
        unmappedSourceSizes.push(m.sourceSize);
      }
    }
  }

  const mappedFactoryTargets = new Set(
    sizeMappings.filter((m) => m.factorySize && m.confirmed).map((m) => m.factorySize as string)
  );
  const unmappedFactorySizes =
    sourceSizeList.length > 0
      ? factorySizeList.filter((fs) => !mappedFactoryTargets.has(fs))
      : [];

  const activeSizeColumns: string[] = [...factorySizeList];
  for (const m of sizeMappings) {
    const target = m.factorySize && m.confirmed ? m.factorySize : m.sourceSize;
    if (!activeSizeColumns.includes(target)) {
      activeSizeColumns.push(target);
    }
  }

  // Hierarchical grouping: PG# -> Factory -> DC#
  const makeGroupKey = (pgNorm: string, facNorm: string, dcNorm: string) =>
    `${pgNorm || 'NOPG'}::${facNorm || 'NOFAC'}::${dcNorm}`;

  const factoryGroups = new Map<string, FactoryDcRow[]>();
  for (const fRow of factoryRows) {
    const key = makeGroupKey(fRow.pgNormalized, fRow.factoryNormalized, fRow.dcNormalized);
    const list = factoryGroups.get(key) || [];
    list.push(fRow);
    factoryGroups.set(key, list);
  }

  const sourceGroups = new Map<string, SourceDcRecord[]>();
  for (const sRow of normalizedSources) {
    const key = makeGroupKey(sRow.pgNormalized, sRow.factoryNormalized, sRow.dcNormalized);
    const list = sourceGroups.get(key) || [];
    list.push(sRow);
    sourceGroups.set(key, list);
  }

  const allGroupKeys = Array.from(
    new Set([...factoryGroups.keys(), ...sourceGroups.keys()])
  );

  const rows: DcReconciliationRow[] = [];
  const allDiscrepancies: DcDiscrepancyItem[] = [];

  for (const key of allGroupKeys) {
    const fRows = factoryGroups.get(key) || [];
    const sRows = sourceGroups.get(key) || [];

    const repFactory = fRows[0];
    const repSource = sRows[0];

    const factoryName = repFactory?.factoryName || repSource?.factoryName || 'Unspecified Factory';
    const factoryNormalized =
      repFactory?.factoryNormalized || repSource?.factoryNormalized || 'UNSPECIFIED';
    const pgNumber = repFactory?.pgNumber || repSource?.pgNumber || 'Unspecified PG#';
    const pgNormalized = repFactory?.pgNormalized || repSource?.pgNormalized || '';
    const dcNumber = repFactory?.dcNumber || repSource?.dcNumber || '';
    const dcNormalized = repFactory?.dcNormalized || repSource?.dcNormalized || '';

    const dateInfo = compareReconcileDates(fRows, sRows);
    const discrepancyTypes = new Set<DiscrepancyType>();
    const rowDiscrepancies: DcDiscrepancyItem[] = [];

    const duplicateCountFactory = fRows.length > 1 ? fRows.length : 0;
    const duplicateCountSource = sRows.length > 1 ? sRows.length : 0;

    const factoryEvidence: DcEvidenceRef | undefined = repFactory
      ? {
          side: 'factory',
          fileName: repFactory.fileName,
          sheetName: repFactory.sheetName,
          rowNumber: repFactory.rowNumber,
          cellRefs: fRows.map((r) => `${r.sheetName}!${r.dcCellRef}`),
          rawDate: dateInfo.factoryDateDisplay,
          dcNumber: repFactory.dcNumber,
          totalQty: fRows.reduce((s, r) => s + r.computedTotal, 0),
        }
      : undefined;

    const sourceEvidence: DcEvidenceRef | undefined = repSource
      ? {
          side: 'source',
          fileName: repSource.sourceLabel,
          sheetName: repSource.sheetName,
          rowNumber: repSource.rowNumber,
          cellRefs: repSource.cellRefs ? Object.values(repSource.cellRefs) : [],
          imageId: repSource.imageId,
          rawDate: dateInfo.sourceDateDisplay,
          dcNumber: repSource.dcNumber,
          totalQty: sRows.reduce((s, r) => s + r.computedTotal, 0),
        }
      : undefined;

    if (duplicateCountFactory > 1) {
      discrepancyTypes.add('DUPLICATE_DC');
      rowDiscrepancies.push({
        id: `${key}::dup_f`,
        type: 'DUPLICATE_DC',
        severity: 'warning',
        factoryName,
        pgNumber,
        dcNumber,
        dateDisplay: dateInfo.factoryDateDisplay || dateInfo.sourceDateDisplay,
        message: `Duplicate DC# ${dcNumber} appears ${duplicateCountFactory} times in Factory Summary (${fRows
          .map((r) => `${r.sheetName}!${r.dcCellRef}`)
          .join(', ')}). Quantities aggregated for comparison.`,
        factoryEvidence,
        sourceEvidence,
      });
    }
    if (duplicateCountSource > 1) {
      discrepancyTypes.add('DUPLICATE_DC');
      rowDiscrepancies.push({
        id: `${key}::dup_s`,
        type: 'DUPLICATE_DC',
        severity: 'warning',
        factoryName,
        pgNumber,
        dcNumber,
        dateDisplay: dateInfo.sourceDateDisplay || dateInfo.factoryDateDisplay,
        message: `Duplicate DC# ${dcNumber} appears ${duplicateCountSource} times in Source data.`,
        factoryEvidence,
        sourceEvidence,
      });
    }

    // Internal reportedTotal vs sum(sizeQtys) sanity check on Factory Summary rows
    for (const fRow of fRows) {
      if (fRow.reportedTotal !== null && fRow.reportedTotal !== fRow.computedTotal) {
        discrepancyTypes.add('TOTAL_QTY_MISMATCH');
        rowDiscrepancies.push({
          id: `${key}::ttl_warn_${fRow.id}`,
          type: 'TOTAL_QTY_MISMATCH',
          severity: 'warning',
          factoryName,
          pgNumber,
          dcNumber,
          dateDisplay: fRow.dateDisplay,
          factoryQty: fRow.reportedTotal,
          sourceQty: fRow.computedTotal,
          diff: fRow.reportedTotal - fRow.computedTotal,
          message: `Factory sheet ${fRow.sheetName} row ${fRow.rowNumber} (${fRow.totalCellRef}) shows Total ${fRow.reportedTotal}, but sum of size columns is ${fRow.computedTotal}.`,
          factoryEvidence,
        });
      }
    }

    const needsReview = sRows.some((r) => r.needsReview || r.confidence === 'low');
    if (needsReview) {
      discrepancyTypes.add('NEEDS_REVIEW');
      rowDiscrepancies.push({
        id: `${key}::review`,
        type: 'NEEDS_REVIEW',
        severity: 'review',
        factoryName,
        pgNumber,
        dcNumber,
        dateDisplay: dateInfo.sourceDateDisplay || dateInfo.factoryDateDisplay,
        message:
          sRows.find((r) => r.uncertainReason)?.uncertainReason ||
          'OCR flagged this DC# or quantity as low-confidence. Please inspect source image and confirm.',
        factoryEvidence,
        sourceEvidence,
      });
    }

    // Aggregate per-size quantities independently
    const factorySizeSum = new Map<string, number>();
    const factoryHasSize = new Set<string>();
    const factoryCellMap = new Map<string, string[]>();
    for (const fRow of fRows) {
      for (const [sz, qty] of Object.entries(fRow.sizeQtys)) {
        factoryHasSize.add(sz);
        factorySizeSum.set(sz, (factorySizeSum.get(sz) || 0) + qty);
        const ref = fRow.sizeCellRefs[sz];
        if (ref) {
          const arr = factoryCellMap.get(sz) || [];
          arr.push(`${fRow.sheetName}!${ref}`);
          factoryCellMap.set(sz, arr);
        }
      }
    }

    const sourceSizeSum = new Map<string, number>();
    const sourceHasSize = new Set<string>();
    const sourceCellMap = new Map<string, string[]>();
    for (const sRow of sRows) {
      for (const [rawSz, qty] of Object.entries(sRow.sizeQtys)) {
        const canonical = sourceToCanonicalSize.get(rawSz) || rawSz;
        sourceHasSize.add(canonical);
        sourceSizeSum.set(canonical, (sourceSizeSum.get(canonical) || 0) + qty);
        const ref = sRow.cellRefs?.[rawSz];
        if (ref) {
          const arr = sourceCellMap.get(canonical) || [];
          arr.push(ref);
          sourceCellMap.set(canonical, arr);
        }
      }
    }

    const missingSide: 'factory' | 'source' | null =
      fRows.length === 0 ? 'factory' : sRows.length === 0 ? 'source' : null;

    if (missingSide === 'factory') {
      discrepancyTypes.add('MISSING_IN_FACTORY');
      rowDiscrepancies.push({
        id: `${key}::miss_f`,
        type: 'MISSING_IN_FACTORY',
        severity: 'warning',
        factoryName,
        pgNumber,
        dcNumber,
        dateDisplay: dateInfo.sourceDateDisplay,
        factoryQty: 0,
        sourceQty: sRows.reduce((s, r) => s + r.computedTotal, 0),
        diff: -sRows.reduce((s, r) => s + r.computedTotal, 0),
        message: `DC# ${dcNumber} (${pgNumber} · ${factoryName}) exists in Source but is missing in Factory Summary Workbook.`,
        sourceEvidence,
      });
    } else if (missingSide === 'source') {
      discrepancyTypes.add('MISSING_IN_SOURCE');
      rowDiscrepancies.push({
        id: `${key}::miss_s`,
        type: 'MISSING_IN_SOURCE',
        severity: 'warning',
        factoryName,
        pgNumber,
        dcNumber,
        dateDisplay: dateInfo.factoryDateDisplay,
        factoryQty: fRows.reduce((s, r) => s + r.computedTotal, 0),
        sourceQty: 0,
        diff: fRows.reduce((s, r) => s + r.computedTotal, 0),
        message: `DC# ${dcNumber} (${pgNumber} · ${factoryName}) exists in Factory Summary (${fRows[0]?.sheetName}!${fRows[0]?.dcCellRef}) but is missing in Source data.`,
        factoryEvidence,
      });
    }

    if (!missingSide && !dateInfo.dateMatch) {
      discrepancyTypes.add('DATE_MISMATCH');
      rowDiscrepancies.push({
        id: `${key}::date`,
        type: 'DATE_MISMATCH',
        severity: 'warning',
        factoryName,
        pgNumber,
        dcNumber,
        dateDisplay: `${dateInfo.factoryDateDisplay || '—'} vs ${dateInfo.sourceDateDisplay || '—'}`,
        message: `Date mismatch on DC# ${dcNumber}: Factory has "${
          dateInfo.factoryDateDisplay || 'Blank'
        }" while Source has "${dateInfo.sourceDateDisplay || 'Blank'}".`,
        factoryEvidence,
        sourceEvidence,
      });
    }

    const sizeComparisons: DcSizeComparison[] = [];
    for (const sz of activeSizeColumns) {
      const fPresent = factoryHasSize.has(sz);
      const sPresent = sourceHasSize.has(sz);
      const fQty = fRows.length > 0 ? (fPresent ? factorySizeSum.get(sz) ?? 0 : 0) : null;
      const sQty = sRows.length > 0 ? (sPresent ? sourceSizeSum.get(sz) ?? 0 : 0) : null;

      const mappingForSz = sizeMappings.find(
        (m) => (m.factorySize && m.confirmed ? m.factorySize : m.sourceSize) === sz
      );
      const isUnmappedCol = Boolean(
        mappingForSz && !mappingForSz.confirmed && factorySizeList.length > 0
      );

      let status: DcSizeComparison['status'] = 'MATCHED';
      let diff: number | null = null;

      if (missingSide === 'factory') {
        status = 'MISSING_FACTORY';
        diff = sQty !== null ? -sQty : null;
      } else if (missingSide === 'source') {
        status = 'MISSING_SOURCE';
        diff = fQty;
      } else if (isUnmappedCol) {
        status = 'UNMAPPED_SIZE';
        diff = (fQty ?? 0) - (sQty ?? 0);
        if (sQty && sQty > 0) {
          discrepancyTypes.add('SIZE_COLUMN_MISMATCH');
        }
      } else {
        diff = (fQty ?? 0) - (sQty ?? 0);
        if (diff !== 0) {
          status = 'MISMATCHED';
          discrepancyTypes.add('SIZE_QTY_MISMATCH');
          rowDiscrepancies.push({
            id: `${key}::sz_${sz}`,
            type: 'SIZE_QTY_MISMATCH',
            severity: 'error',
            factoryName,
            pgNumber,
            dcNumber,
            dateDisplay: dateInfo.factoryDateDisplay || dateInfo.sourceDateDisplay,
            sizeKey: sz,
            factoryQty: fQty,
            sourceQty: sQty,
            diff,
            message: `Size ${sz} mismatch on DC# ${dcNumber}: Factory = ${fQty ?? 0}, Source = ${
              sQty ?? 0
            } (Diff ${diff > 0 ? `+${diff}` : diff}).`,
            factoryEvidence,
            sourceEvidence,
          });
        }
      }

      const sourceLabels = canonicalToSourceLabels.get(sz);
      sizeComparisons.push({
        sizeKey: sz,
        factorySizeLabel: sz,
        sourceSizeLabel: sourceLabels?.join(' + ') || sz,
        factoryQty: fQty,
        sourceQty: sQty,
        diff,
        status,
        factoryCellRef: factoryCellMap.get(sz)?.join(', '),
        sourceCellRef: sourceCellMap.get(sz)?.join(', '),
      });
    }

    const factoryTotal = fRows.reduce((s, r) => s + r.computedTotal, 0);
    const sourceTotal = sRows.reduce((s, r) => s + r.computedTotal, 0);
    const totalDiff = factoryTotal - sourceTotal;

    let overallStatus: ReconcileRowStatus = 'MATCHED';
    if (missingSide) {
      overallStatus = 'MISSING';
    } else if (discrepancyTypes.has('SIZE_QTY_MISMATCH') || totalDiff !== 0) {
      overallStatus = 'MISMATCHED';
    } else if (discrepancyTypes.has('DATE_MISMATCH')) {
      overallStatus = 'DATE_MISMATCH';
    } else if (discrepancyTypes.has('DUPLICATE_DC')) {
      overallStatus = 'DUPLICATE_DC';
    } else if (needsReview || discrepancyTypes.has('SIZE_COLUMN_MISMATCH')) {
      overallStatus = 'NEEDS_REVIEW';
    }

    allDiscrepancies.push(...rowDiscrepancies);
    rows.push({
      id: key,
      factoryName,
      factoryNormalized,
      pgNumber,
      pgNormalized,
      dcNumber,
      dcNormalized,
      factoryDateDisplay: dateInfo.factoryDateDisplay,
      factoryDateIso: dateInfo.factoryDateIso,
      sourceDateDisplay: dateInfo.sourceDateDisplay,
      sourceDateIso: dateInfo.sourceDateIso,
      dateMatch: dateInfo.dateMatch,
      overallStatus,
      discrepancyTypes: Array.from(discrepancyTypes),
      sizeComparisons,
      factoryTotal,
      sourceTotal,
      totalDiff,
      factoryMatchedRows: fRows,
      sourceMatchedRows: sRows,
      discrepancies: rowDiscrepancies,
      needsReview,
      duplicateCountFactory,
      duplicateCountSource,
      missingSide,
    });
  }

  // Sort deterministically: Factory -> PG# -> Date -> Numeric DC#
  rows.sort((a, b) => {
    const fCmp = a.factoryName.localeCompare(b.factoryName);
    if (fCmp !== 0) return fCmp;
    const pgCmp = a.pgNormalized.localeCompare(b.pgNormalized, undefined, { numeric: true });
    if (pgCmp !== 0) return pgCmp;
    const dCmp = (a.factoryDateIso || a.sourceDateIso || a.factoryDateDisplay || '').localeCompare(
      b.factoryDateIso || b.sourceDateIso || b.factoryDateDisplay || ''
    );
    if (dCmp !== 0) return dCmp;
    return a.dcNormalized.localeCompare(b.dcNormalized, undefined, { numeric: true });
  });

  // Summary metrics and total verification invariant
  const matchedCount = rows.filter((r) => r.overallStatus === 'MATCHED').length;
  const mismatchedCount = rows.filter((r) => r.overallStatus === 'MISMATCHED').length;
  const missingInFactoryCount = rows.filter((r) => r.missingSide === 'factory').length;
  const missingInSourceCount = rows.filter((r) => r.missingSide === 'source').length;
  const missingCount = missingInFactoryCount + missingInSourceCount;
  const dateMismatchCount = rows.filter((r) => r.discrepancyTypes.includes('DATE_MISMATCH')).length;
  const duplicateDcCount = rows.filter((r) => r.discrepancyTypes.includes('DUPLICATE_DC')).length;
  const needsReviewCount = rows.filter((r) => r.needsReview).length;
  const sizeColumnMismatchCount = unmappedSourceSizes.length;
  const totalQtyWarningCount = rows.filter((r) =>
    r.discrepancyTypes.includes('TOTAL_QTY_MISMATCH')
  ).length;

  const grandFactoryTotal = factoryRows.reduce((s, r) => s + r.computedTotal, 0);
  const grandSourceTotal = normalizedSources.reduce((s, r) => s + r.computedTotal, 0);
  const reconciledRowsFactorySum = rows.reduce((s, r) => s + r.factoryTotal, 0);
  const reconciledRowsSourceSum = rows.reduce((s, r) => s + r.sourceTotal, 0);
  const totalsMathValid =
    grandFactoryTotal === reconciledRowsFactorySum &&
    grandSourceTotal === reconciledRowsSourceSum;

  // Factory-wise summaries
  const facMap = new Map<string, DcFactorySummaryMetric>();
  for (const r of rows) {
    const cur = facMap.get(r.factoryName) || {
      factoryName: r.factoryName,
      totalDcs: 0,
      matchedDcs: 0,
      mismatchedDcs: 0,
      missingDcs: 0,
      factoryTotal: 0,
      sourceTotal: 0,
      totalDiff: 0,
    };
    cur.totalDcs += 1;
    if (r.overallStatus === 'MATCHED') cur.matchedDcs += 1;
    if (r.overallStatus === 'MISMATCHED') cur.mismatchedDcs += 1;
    if (r.overallStatus === 'MISSING') cur.missingDcs += 1;
    cur.factoryTotal += r.factoryTotal;
    cur.sourceTotal += r.sourceTotal;
    cur.totalDiff = cur.factoryTotal - cur.sourceTotal;
    facMap.set(r.factoryName, cur);
  }

  // PG#-wise summaries
  const pgMap = new Map<string, DcPgSummaryMetric>();
  for (const r of rows) {
    const cur = pgMap.get(r.pgNumber) || {
      pgNumber: r.pgNumber,
      factoryNames: [],
      totalDcs: 0,
      matchedDcs: 0,
      mismatchedDcs: 0,
      missingDcs: 0,
      factoryTotal: 0,
      sourceTotal: 0,
      totalDiff: 0,
    };
    if (!cur.factoryNames.includes(r.factoryName)) {
      cur.factoryNames.push(r.factoryName);
    }
    cur.totalDcs += 1;
    if (r.overallStatus === 'MATCHED') cur.matchedDcs += 1;
    if (r.overallStatus === 'MISMATCHED') cur.mismatchedDcs += 1;
    if (r.overallStatus === 'MISSING') cur.missingDcs += 1;
    cur.factoryTotal += r.factoryTotal;
    cur.sourceTotal += r.sourceTotal;
    cur.totalDiff = cur.factoryTotal - cur.sourceTotal;
    pgMap.set(r.pgNumber, cur);
  }

  return {
    rows,
    discrepancies: allDiscrepancies,
    summary: {
      totalDcRecords: rows.length,
      matchedCount,
      mismatchedCount,
      missingCount,
      missingInFactoryCount,
      missingInSourceCount,
      dateMismatchCount,
      duplicateDcCount,
      needsReviewCount,
      sizeColumnMismatchCount,
      totalQtyWarningCount,
      grandFactoryTotal,
      grandSourceTotal,
      grandTotalDiff: grandFactoryTotal - grandSourceTotal,
      reconciledRowsFactorySum,
      reconciledRowsSourceSum,
      totalsMathValid,
      factorySummaries: Array.from(facMap.values()),
      pgSummaries: Array.from(pgMap.values()),
      unmappedSourceSizes,
      unmappedFactorySizes,
    },
    activeSizeColumns,
    sizeMappings,
    generatedAtIso: new Date().toISOString(),
  };
}

export function filterDcReconciliationRows(
  rows: DcReconciliationRow[],
  options: {
    tab?: DcFilterTab;
    search?: string;
    factoryFilter?: string;
    pgFilter?: string;
  }
): DcReconciliationRow[] {
  const tab = options.tab || 'ALL';
  const q = (options.search || '').trim().toLowerCase();
  const facFilter = options.factoryFilter || 'ALL';
  const pgFilter = options.pgFilter || 'ALL';

  return rows.filter((row) => {
    if (facFilter !== 'ALL' && row.factoryName !== facFilter) return false;
    if (pgFilter !== 'ALL' && row.pgNumber !== pgFilter) return false;

    if (tab === 'MATCHED' && row.overallStatus !== 'MATCHED') return false;
    if (tab === 'MISMATCHED' && row.overallStatus !== 'MISMATCHED') return false;
    if (tab === 'MISSING' && row.overallStatus !== 'MISSING') return false;
    if (tab === 'DATE_MISMATCH' && !row.discrepancyTypes.includes('DATE_MISMATCH')) return false;
    if (tab === 'DUPLICATE_DC' && !row.discrepancyTypes.includes('DUPLICATE_DC')) return false;

    if (!q) return true;
    const hay = [
      row.factoryName,
      row.pgNumber,
      row.dcNumber,
      row.dcNormalized,
      row.factoryDateDisplay,
      row.sourceDateDisplay,
      row.overallStatus,
      ...row.discrepancyTypes,
      ...row.sizeComparisons.map((s) => `${s.sizeKey}:${s.factoryQty ?? 0}/${s.sourceQty ?? 0}`),
    ]
      .join(' ')
      .toLowerCase();
    return hay.includes(q);
  });
}

/**
 * Build realistic multi-factory / multi-PG summary workbook (with side-by-side layout & merged cells)
 * and matching Source dataset covering every discrepancy case for instant testing/demo.
 */
export function createSampleDcReconciliationBundle(): {
  factoryWorkbook: FactoryDcWorkbook;
  sourceRecords: SourceDcRecord[];
} {
  const wb = XLSX.utils.book_new();

  // Complex sheet: Side-by-side ALEX 9 (PG#36635) on cols A..F and ALEX 3 (PG#36640) on cols H..M
  const aoa: unknown[][] = [
    ['ALEX 9 - PG#36635 Production Summary', '', '', '', '', '', '', 'ALEX 3 - PG#36640 Production Summary', '', '', '', '', ''],
    ['Date', 'DC#', 'XS-S', 'M-L', 'XL-XXL', 'Total', '', 'Date', 'DC#', 'XS-S', 'M-L', 'XL-XXL', 'Total'],
    ['20-Oct-2026', '#0031', 120, 180, 90, 390, '', '20-Oct-2026', '#0101', 100, 140, 80, 320],
    ['', '#0032', 110, 156, 82, 348, '', '21-Oct-2026', '#0102', 95, 130, 75, 300],
    ['21-Oct-2026', '#0033', 140, 200, 100, 440, '', '', '', '', '', '', ''],
    ['21-Oct-2026', '#0034', 50, 70, 30, 150, '', '', '', '', '', '', ''],
    ['21-Oct-2026', '#0034', 25, 30, 20, 75, '', '', '', '', '', '', ''],
    ['22-Oct-2026', '#0035', 80, 100, 60, 240, '', '', '', '', '', '', ''],
  ];

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!merges'] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 5 } },
    { s: { r: 0, c: 7 }, e: { r: 0, c: 12 } },
    { s: { r: 2, c: 0 }, e: { r: 3, c: 0 } }, // Merged Date 20-Oct-2026 for #0031 and #0032
  ];
  XLSX.utils.book_append_sheet(wb, ws, 'Daily DC Summary');

  const ab = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  const factoryWorkbook = parseFactoryDcSummaryWorkbookBuffer(
    ab,
    'Sample_Multi_Factory_DC_Summary_2026.xlsx',
    'sample-dc-wb-1'
  );

  const mkSource = (
    id: string,
    factoryName: string,
    pgNumber: string,
    dcNumber: string,
    dateDisplay: string,
    dateIso: string,
    sizeQtys: Record<string, number>,
    confidence: OcrConfidence = 'high',
    needsReview = false,
    uncertainReason?: string
  ): SourceDcRecord => {
    const computedTotal = Object.values(sizeQtys).reduce((s, v) => s + v, 0);
    return {
      id,
      sourceType: 'excel',
      sourceLabel: 'Sample_Source_DC_Slip.xlsx · R2',
      factoryName,
      factoryNormalized: normalizeFactoryKey(factoryName),
      pgNumber,
      pgNormalized: normalizePgKey(pgNumber),
      dcNumber,
      dcNormalized: normalizeDcKey(dcNumber),
      rawDate: dateDisplay,
      dateIso,
      monthDayKey: dateIso.slice(5),
      dateDisplay,
      dateAmbiguous: false,
      sizeQtys,
      computedTotal,
      confidence,
      needsReview,
      uncertainReason,
    };
  };

  const sourceRecords: SourceDcRecord[] = [
    // Exact match (#0031 vs 0031 leading-zero normalization)
    mkSource('s1', 'ALEX 9', 'PG#36635', '0031', '20-Oct-2026', '2026-10-20', {
      'XS-S': 120,
      'M-L': 180,
      'XL-XXL': 90,
    }),
    // Size qty mismatch on M-L (-4) and XL-XXL (+2)
    mkSource('s2', 'ALEX 9', 'PG#36635', '0032', '20-Oct-2026', '2026-10-20', {
      'XS-S': 110,
      'M-L': 160,
      'XL-XXL': 80,
    }),
    // Date mismatch (Factory 21-Oct vs Source 22-Oct)
    mkSource('s3', 'ALEX 9', 'PG#36635', '#0033', '22-Oct-2026', '2026-10-22', {
      'XS-S': 140,
      'M-L': 200,
      'XL-XXL': 100,
    }),
    // Duplicate in Factory (75+75? Factory summed 75, 100, 50 = 225; Source matches sum)
    mkSource('s4', 'ALEX 9', 'PG#36635', '0034', '21-Oct-2026', '2026-10-21', {
      'XS-S': 75,
      'M-L': 100,
      'XL-XXL': 50,
    }),
    // Missing in Factory (#0036)
    mkSource(
      's5',
      'ALEX 9',
      'PG#36635',
      '#0036',
      '22-Oct-2026',
      '2026-10-22',
      { 'XS-S': 60, 'M-L': 90, 'XL-XXL': 45 },
      'medium',
      true,
      'Sample low-contrast slip row marked for human review.'
    ),
    // Side-by-side block ALEX 3 matches
    mkSource('s6', 'ALEX 3', 'PG#36640', '0101', '20-Oct-2026', '2026-10-20', {
      'XS-S': 100,
      'M-L': 140,
      'XL-XXL': 80,
    }),
    mkSource('s7', 'ALEX 3', 'PG#36640', '#0102', '21-Oct-2026', '2026-10-21', {
      'XS-S': 95,
      'M-L': 125,
      'XL-XXL': 75,
    }),
  ];

  return { factoryWorkbook, sourceRecords };
}

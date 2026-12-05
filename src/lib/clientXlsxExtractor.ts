import * as XLSX from 'xlsx';
import type { FactoryName } from '../shared/plannerTypes.ts';

function toIsoDateUtc(year: number, monthIndex: number, day: number): string | null {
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

function formatCellValue(rawValue: unknown): string {
  if (rawValue === null || rawValue === undefined) return '';
  if (rawValue instanceof Date) {
    return (
      toIsoDateUtc(
        rawValue.getUTCFullYear(),
        rawValue.getUTCMonth(),
        rawValue.getUTCDate()
      ) ?? ''
    );
  }
  if (typeof rawValue === 'number') {
    return Number.isFinite(rawValue) ? String(rawValue) : '';
  }
  if (typeof rawValue === 'boolean') {
    return rawValue ? 'TRUE' : 'FALSE';
  }
  return String(rawValue).trim();
}

function escapeCsvCell(raw: string): string {
  const s = raw ?? '';
  if (s.includes(',') || s.includes('"') || s.includes('\n') || s.includes('\r')) {
    return `"${s.replace(/"/g, '""')}"`;
  }
  return s;
}

function encodeCsvRows(rows: string[][]): string {
  return rows.map((row) => row.map(escapeCsvCell).join(',')).join('\n');
}

function detectFactoryHint(raw: string): FactoryName | null {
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

function normalizePgToken(raw: string): string | null {
  const clean = raw.trim().toUpperCase();
  if (!clean) return null;
  const m = clean.match(/PG[\s#\-:]*(\d{3,8})/i);
  if (m) return `PG-${m[1]}`;
  if (/^\d{4,7}$/.test(clean)) return `PG-${clean}`;
  return null;
}

function normalizeHeaderToken(raw: string): string {
  return raw.trim().toLowerCase().replace(/[^a-z0-9#]+/g, ' ').trim();
}

function findHeaderRowIndex(matrix: string[][]): number {
  for (let i = 0; i < Math.min(15, matrix.length); i++) {
    const joined = matrix[i].map(normalizeHeaderToken).join(' | ');
    const hasPg = /\bpg\b|pg#|pg no|pg number|\bp\s*g\b/.test(joined);
    const hasId = /\bpo\b|po no|po#|po number|purchase order|\bstyle\b|\bline\b|\bfloor\b|\bdate\b/.test(
      joined
    );
    const hasProd =
      /input|cut|pack|packed|packing|output|sew|sewing|prod|production|finish|carton|ctn|poly|qty|pcs|total|ttl|factory|unit|date|line|floor|target|fo/.test(
        joined
      );
    if ((hasPg && hasProd) || (hasId && /\b(input|cut|cutting|output|sew|sewing|pack|packed|packing)\b/.test(joined))) {
      return i;
    }
  }
  return 0;
}

export interface ClientXlsxExtractResult {
  sheetNames: string[];
  chunks: string[];
  totalDataRows: number;
}

/**
 * Browser-side XLSX -> bounded CSV chunk extractor.
 * Offloads heavy ZIP/XML SheetJS parsing to the Admin browser so Cloudflare Worker
 * CPU stays near 0 ms on the Workers Free Plan.
 */
export function extractXlsxBufferToCsvBatches(
  buffer: Uint8Array,
  options?: {
    maxDataRowsPerChunk?: number;
    sourceLabel?: string;
    defaultFactory?: FactoryName | null;
    referenceDateIso?: string;
  }
): ClientXlsxExtractResult {
  if (!buffer || buffer.length < 32) {
    throw new Error('Excel workbook payload is empty or truncated.');
  }
  const startsWithPk = buffer[0] === 0x50 && buffer[1] === 0x4b;
  const isValidZipPk =
    startsWithPk &&
    ((buffer[2] === 0x03 && buffer[3] === 0x04) || (buffer[2] === 0x05 && buffer[3] === 0x06));
  if (!isValidZipPk) {
    throw new Error('Corrupt or invalid XLSX ZIP workbook header.');
  }

  const maxRows = Math.max(10, Math.min(60, options?.maxDataRowsPerChunk ?? 60));
  const refDate = options?.referenceDateIso || new Date().toISOString().slice(0, 10);
  const sourceFactory =
    options?.defaultFactory ??
    (options?.sourceLabel ? detectFactoryHint(options.sourceLabel) : null);

  const wb = XLSX.read(buffer, {
    type: 'array',
    cellDates: true,
    cellStyles: false,
    cellFormula: false,
    cellHTML: false,
    cellNF: false,
    dense: true,
  });

  const readableSheetNames = (wb.SheetNames || []).filter((name) => {
    const upper = name.trim().toUpperCase();
    return upper !== 'NOTE' && upper !== 'NOTES';
  });

  if (readableSheetNames.length === 0) {
    throw new Error('Excel workbook contains no readable worksheets.');
  }

  const chunks: string[] = [];
  let totalDataRows = 0;

  const pushMatrixInChunks = (headerRow: string[], dataRows: string[][]) => {
    if (dataRows.length === 0) return;
    for (let i = 0; i < dataRows.length; i += maxRows) {
      const slice = dataRows.slice(i, i + maxRows);
      totalDataRows += slice.length;
      chunks.push(encodeCsvRows([headerRow, ...slice]));
    }
  };

  for (const name of readableSheetNames) {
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
        const s = formatCellValue(row[c]);
        if (s) hasVal = true;
        cells.push(s);
      }
      if (hasVal) matrix.push(cells);
    }

    if (matrix.length < 2) continue;

    const tabFactory = detectFactoryHint(name) ?? sourceFactory;

    // Detect individual PG# follow-up metadata block in rows 0..9
    let pgFromMeta: string | null = null;
    let lineFromMeta = '';
    let styleFromMeta = '';
    let dailyTargetFromMeta = '';
    let inputFromMeta = '';
    let outputFromMeta = '';
    let packFromMeta = '';
    let remarkFromMeta = '';
    let topDate = '';

    for (let r = 0; r < Math.min(10, matrix.length); r++) {
      const row = matrix[r];
      const k = (row[0] || '').trim().toLowerCase();
      const v = (row[1] || '').trim();
      if (k === 'pg' || k === 'pg#' || k === 'pg no') pgFromMeta = normalizePgToken(v);
      else if (k === 'line' || k === 'line no') lineFromMeta = v;
      else if (k === 'des' || k === 'style') styleFromMeta = v;
      else if (/per\s*day\s*target|daily\s*target|target\s*\/?\s*day/.test(k) && v) {
        dailyTargetFromMeta = v;
      } else if (
        /^(input|input\s*qty|cutting\s*input|cut\s*input|line\s*input|sewing\s*input|sew\s*input|ttl\s*input|total\s*input|input\s*till)$/.test(k) &&
        v
      ) {
        inputFromMeta = v;
      } else if (/^(output|output\s*qty|sewing\s*output|sew\s*output|ttl\s*output|total\s*output)$/.test(k) && v) {
        outputFromMeta = v;
      } else if (/^(packing|packed|packing\s*qty|packed\s*qty|ttl\s*pack|total\s*pack)$/.test(k) && v) {
        packFromMeta = v;
      } else if (/remark|fo\s*status|release\s*status|summary/.test(k) && v) {
        remarkFromMeta = remarkFromMeta ? `${remarkFromMeta} · ${v}` : v;
      }
      if (!topDate && r < 4) {
        for (let c = 0; c < Math.min(row.length - 1, 14); c++) {
          const lbl = (row[c] || '').trim().toLowerCase();
          if ((lbl === 'date' || lbl === 'update date') && row[c + 1]) {
            topDate = row[c + 1];
            break;
          }
        }
      }
    }

    // Also scan PO table (Qty, Input - till, Output - till, Pack - till) inside PG tab
    let poHeaderIdx = -1;
    let poQtyCol = -1;
    let poInputCol = -1;
    let poOutCol = -1;
    let poPackCol = -1;
    let poTtlQty = '';
    let poTtlInput = '';
    let poTtlOutput = '';
    let poTtlPack = '';
    for (let r = 0; r < Math.min(25, matrix.length); r++) {
      const normCells = matrix[r].map(normalizeHeaderToken);
      const c0 = normCells[0] || '';
      if (poHeaderIdx === -1) {
        if (normCells.includes('date')) continue;
        const qCol = normCells.findIndex((t) => t === 'qty' || t === 'order qty' || t === 'po qty');
        const iCol = normCells.findIndex((t) =>
          /^(input till|input - till|ttl input|total input|input qty|cutting input|cut input|line input|sewing input|sew input|input)$/.test(
            t
          )
        );
        const oCol = normCells.findIndex((t) =>
          /^(output till|output - till|ttl output|total output|output qty|sewing output|sew output|output)$/.test(t)
        );
        const pCol = normCells.findIndex((t) =>
          /^(pack till|pack - till|ttl pack|total pack|packing qty|packed qty|packing|packed)$/.test(t)
        );
        if (qCol !== -1 && (normCells.includes('po') || normCells.includes('color') || iCol !== -1 || oCol !== -1 || pCol !== -1)) {
          poHeaderIdx = r;
          poQtyCol = qCol;
          poInputCol = iCol;
          poOutCol = oCol;
          poPackCol = pCol;
        }
      } else if (c0.includes('po data ttl')) {
        if (poQtyCol !== -1 && matrix[r][poQtyCol]) poTtlQty = matrix[r][poQtyCol];
        if (poInputCol !== -1 && matrix[r][poInputCol]) poTtlInput = matrix[r][poInputCol];
        if (poOutCol !== -1 && matrix[r][poOutCol]) poTtlOutput = matrix[r][poOutCol];
        if (poPackCol !== -1 && matrix[r][poPackCol]) poTtlPack = matrix[r][poPackCol];
        break;
      }
    }

    const pgTabNumber = pgFromMeta ?? normalizePgToken(name);
    if (pgTabNumber) {
      // Find daily/metric sub-table header row inside PG tab (typically below metadata rows)
      let subHeaderIdx = -1;
      for (let i = 0; i < Math.min(24, matrix.length); i++) {
        const joined = matrix[i].map(normalizeHeaderToken).join(' | ');
        if (
          /\bdate\b/.test(joined) &&
          /\b(input|cut|cutting|output|sew|sewing|pack|packed|packing|qty|pcs)\b/.test(joined)
        ) {
          subHeaderIdx = i;
          break;
        }
      }
      if (subHeaderIdx !== -1 && subHeaderIdx + 1 < matrix.length) {
        const subHeader = matrix[subHeaderIdx];
        const normSubHeader = subHeader.map(normalizeHeaderToken);
        const hasPgInSub = normSubHeader.some((h) => ['pg', 'pg#', 'pg no', 'pg number'].includes(h));
        const hasOrderQtyInSub = normSubHeader.some((h) =>
          /order qty|planned qty|po qty/.test(h)
        );
        const injectedHeader = [
          ...(tabFactory ? ['Factory'] : []),
          ...(!hasPgInSub ? ['PG#'] : []),
          'Line',
          'Style',
          ...(!hasOrderQtyInSub && poTtlQty ? ['Order Qty'] : []),
          ...subHeader,
        ];
        const injectedRows = matrix.slice(subHeaderIdx + 1).map((r) => [
          ...(tabFactory ? [tabFactory] : []),
          ...(!hasPgInSub ? [pgTabNumber] : []),
          lineFromMeta,
          styleFromMeta,
          ...(!hasOrderQtyInSub && poTtlQty ? [poTtlQty] : []),
          ...r,
        ]);
        pushMatrixInChunks(injectedHeader, injectedRows);
        continue;
      } else if (
        pgFromMeta ||
        dailyTargetFromMeta ||
        inputFromMeta ||
        outputFromMeta ||
        packFromMeta ||
        poTtlQty ||
        poTtlInput
      ) {
        const header = [
          'Date',
          ...(tabFactory ? ['Factory'] : []),
          'PG#',
          'Line',
          'Style',
          'Order Qty',
          'Daily Target',
          'Input Qty',
          'Output Qty',
          'Packing Qty',
          'Remarks',
        ];
        const row = [
          topDate || refDate,
          ...(tabFactory ? [tabFactory] : []),
          pgTabNumber,
          lineFromMeta,
          styleFromMeta,
          poTtlQty,
          dailyTargetFromMeta,
          poTtlInput || inputFromMeta,
          poTtlOutput || outputFromMeta,
          poTtlPack || packFromMeta,
          remarkFromMeta,
        ];
        pushMatrixInChunks(header, [row]);
        continue;
      }
    }

    const headerIdx = findHeaderRowIndex(matrix);
    const rawHeader = matrix[headerIdx] || [];
    const normHeaders = rawHeader.map(normalizeHeaderToken);
    const hasFactoryCol = normHeaders.some((h) =>
      ['factory', 'unit', 'plant', 'fac', 'factory name'].includes(h)
    );
    const hasPgCol = normHeaders.some((h) => ['pg', 'pg#', 'pg no', 'pg number'].includes(h));
    const dataRows = matrix.slice(headerIdx + 1);
    if (dataRows.length === 0) continue;

    const prependCols: string[] = [];
    if (!hasFactoryCol && tabFactory) prependCols.push('Factory');
    if (!hasPgCol && pgTabNumber) prependCols.push('PG#');

    if (prependCols.length > 0) {
      pushMatrixInChunks(
        [...prependCols, ...rawHeader],
        dataRows.map((r) => [
          ...(!hasFactoryCol && tabFactory ? [tabFactory] : []),
          ...(!hasPgCol && pgTabNumber ? [pgTabNumber] : []),
          ...r,
        ])
      );
    } else {
      pushMatrixInChunks(rawHeader, dataRows);
    }
  }

  return {
    sheetNames: readableSheetNames,
    chunks,
    totalDataRows,
  };
}

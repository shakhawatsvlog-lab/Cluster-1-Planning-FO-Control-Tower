import ExcelJS from 'exceljs';
import type {
  DcExportScope,
  DcReconciliationResult,
  DcReconciliationRow,
  ReconcileRowStatus,
} from './dcReconcileTypes.ts';

const PALETTE = {
  navy: 'FF0F172A',
  navyMid: 'FF1E293B',
  emeraldDark: 'FF065F46',
  white: 'FFFFFFFF',
  border: 'FFCBD5E1',
  slateBg: 'FFF8FAFC',
  greenFill: 'FFDCFCE7',
  greenText: 'FF166534',
  redFill: 'FFFEE2E2',
  redText: 'FF991B1B',
  yellowFill: 'FFFEF9C3',
  yellowText: 'FF854D0E',
  orangeFill: 'FFFFEDD5',
  orangeText: 'FF9A3412',
  greyFill: 'FFF1F5F9',
  greyText: 'FF475569',
};

const THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: PALETTE.border } },
  left: { style: 'thin', color: { argb: PALETTE.border } },
  bottom: { style: 'thin', color: { argb: PALETTE.border } },
  right: { style: 'thin', color: { argb: PALETTE.border } },
};

function styleHeaderRow(row: ExcelJS.Row, colCount: number, fillArgb = PALETTE.navy) {
  row.height = 24;
  for (let c = 1; c <= colCount; c++) {
    const cell = row.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fillArgb } };
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: PALETTE.white } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = THIN_BORDER;
  }
}

function getStatusColors(status: ReconcileRowStatus): { fill: string; text: string; label: string } {
  switch (status) {
    case 'MATCHED':
      return { fill: PALETTE.greenFill, text: PALETTE.greenText, label: 'MATCHED' };
    case 'MISMATCHED':
      return { fill: PALETTE.redFill, text: PALETTE.redText, label: 'QUANTITY MISMATCH' };
    case 'MISSING':
      return { fill: PALETTE.yellowFill, text: PALETTE.yellowText, label: 'MISSING DC#' };
    case 'DATE_MISMATCH':
      return { fill: PALETTE.yellowFill, text: PALETTE.yellowText, label: 'DATE MISMATCH' };
    case 'DUPLICATE_DC':
      return { fill: PALETTE.orangeFill, text: PALETTE.orangeText, label: 'DUPLICATE DC#' };
    case 'NEEDS_REVIEW':
    default:
      return { fill: PALETTE.greyFill, text: PALETTE.greyText, label: 'NEEDS REVIEW' };
  }
}

export interface DcExportOptions {
  scope: DcExportScope;
  factoryFilter?: string;
  pgFilter?: string;
  dcFilter?: string;
}

export function selectRowsForExport(
  result: DcReconciliationResult,
  options: DcExportOptions
): { rows: DcReconciliationRow[]; scopeTitle: string } {
  const { scope, factoryFilter, pgFilter, dcFilter } = options;
  let rows = [...result.rows];
  let scopeTitle = 'Full Reconciliation Report';

  if (scope === 'mismatched') {
    rows = rows.filter((r) => r.overallStatus !== 'MATCHED');
    scopeTitle = 'Mismatched & Exception Records Only';
  } else if (scope === 'matched') {
    rows = rows.filter((r) => r.overallStatus === 'MATCHED');
    scopeTitle = 'Matched Records Only';
  } else if (scope === 'factory') {
    if (factoryFilter && factoryFilter !== 'ALL') {
      rows = rows.filter((r) => r.factoryName === factoryFilter);
      scopeTitle = `Factory-Wise Report (${factoryFilter})`;
    } else {
      scopeTitle = 'Factory-Wise Report (All Factories)';
    }
  } else if (scope === 'pg') {
    if (pgFilter && pgFilter !== 'ALL') {
      rows = rows.filter((r) => r.pgNumber === pgFilter);
      scopeTitle = `PG#-Wise Report (${pgFilter})`;
    } else {
      scopeTitle = 'PG#-Wise Report (All PG#s)';
    }
  } else if (scope === 'dc_detailed') {
    if (dcFilter && dcFilter.trim()) {
      const q = dcFilter.trim().toLowerCase();
      rows = rows.filter(
        (r) =>
          r.dcNumber.toLowerCase().includes(q) ||
          r.dcNormalized.toLowerCase().includes(q)
      );
      scopeTitle = `DC#-Wise Detailed Report (${dcFilter.trim()})`;
    } else {
      scopeTitle = 'DC#-Wise Detailed Report';
    }
  }

  return { rows, scopeTitle };
}

export async function buildDcReconciliationWorkbookBuffer(
  result: DcReconciliationResult,
  options: DcExportOptions = { scope: 'full' }
): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'SheetLens — DC# & Size-Wise Reconciliation Engine';
  wb.created = new Date();
  wb.calcProperties.fullCalcOnLoad = true;

  const { rows: scopedRows, scopeTitle } = selectRowsForExport(result, options);
  const scopedIds = new Set(scopedRows.map((r) => r.id));
  const scopedDiscrepancies = result.discrepancies.filter((d) =>
    scopedRows.some(
      (r) =>
        r.factoryName === d.factoryName &&
        r.pgNumber === d.pgNumber &&
        r.dcNumber === d.dcNumber
    )
  );
  const sizes = result.activeSizeColumns;

  // =========================================================================
  // SHEET 1: SUMMARY DASHBOARD
  // =========================================================================
  const wsSummary = wb.addWorksheet('Summary Dashboard', {
    views: [{ state: 'frozen', ySplit: 3 }],
  });
  wsSummary.mergeCells('A1:G1');
  const titleCell = wsSummary.getCell('A1');
  titleCell.value = `SheetLens — DC# & Size-Wise Reconciliation (${scopeTitle})`;
  titleCell.font = { name: 'Calibri', size: 14, bold: true, color: { argb: PALETTE.white } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.navy } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  wsSummary.getRow(1).height = 30;

  wsSummary.mergeCells('A2:G2');
  const metaCell = wsSummary.getCell('A2');
  metaCell.value = `Generated: ${new Date(result.generatedAtIso).toLocaleString()} · Records in Scope: ${
    scopedRows.length
  } of ${result.rows.length} · Math Verified: ${
    result.summary.totalsMathValid ? 'YES' : 'CHECK'
  }`;
  metaCell.font = { name: 'Calibri', size: 10, color: { argb: PALETTE.greyText } };
  metaCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.slateBg } };
  wsSummary.getRow(2).height = 20;

  wsSummary.addRow([]);
  const kpiHeader = wsSummary.addRow([
    'Metric',
    'Full Run Value',
    'Filtered Scope Value',
    'Status Notes',
  ]);
  styleHeaderRow(kpiHeader, 4, PALETTE.emeraldDark);

  const scopedFactoryTotal = scopedRows.reduce((s, r) => s + r.factoryTotal, 0);
  const scopedSourceTotal = scopedRows.reduce((s, r) => s + r.sourceTotal, 0);

  const kpiRows: Array<[string, number | string, number | string, string, string?]> = [
    ['Total DC# Records', result.summary.totalDcRecords, scopedRows.length, 'Unique Factory+PG#+DC# keys'],
    [
      'Matched DC#',
      result.summary.matchedCount,
      scopedRows.filter((r) => r.overallStatus === 'MATCHED').length,
      'Exact DC#, Date, and all Sizes matched',
      PALETTE.greenFill,
    ],
    [
      'Mismatched DC#',
      result.summary.mismatchedCount,
      scopedRows.filter((r) => r.overallStatus === 'MISMATCHED').length,
      'At least one size or total qty differs',
      PALETTE.redFill,
    ],
    [
      'Missing DC#',
      result.summary.missingCount,
      scopedRows.filter((r) => r.overallStatus === 'MISSING').length,
      `Factory missing: ${result.summary.missingInFactoryCount} · Source missing: ${result.summary.missingInSourceCount}`,
      PALETTE.yellowFill,
    ],
    [
      'Date Mismatches',
      result.summary.dateMismatchCount,
      scopedRows.filter((r) => r.discrepancyTypes.includes('DATE_MISMATCH')).length,
      'DC# matched but date differs',
      PALETTE.yellowFill,
    ],
    [
      'Duplicate DC# Flags',
      result.summary.duplicateDcCount,
      scopedRows.filter((r) => r.discrepancyTypes.includes('DUPLICATE_DC')).length,
      'Repeated DC# occurrences aggregated',
      PALETTE.orangeFill,
    ],
    ['Grand Factory Qty', result.summary.grandFactoryTotal, scopedFactoryTotal, 'Sum of Factory Summary sizes'],
    ['Grand Source Qty', result.summary.grandSourceTotal, scopedSourceTotal, 'Sum of Source sizes'],
    [
      'Net Qty Difference (Factory - Source)',
      result.summary.grandTotalDiff,
      scopedFactoryTotal - scopedSourceTotal,
      result.summary.grandTotalDiff === 0 ? 'Balanced' : 'Variance Detected',
      result.summary.grandTotalDiff === 0 ? PALETTE.greenFill : PALETTE.redFill,
    ],
  ];

  for (const [label, fullVal, scopeVal, note, fill] of kpiRows) {
    const r = wsSummary.addRow([label, fullVal, scopeVal, note]);
    for (let c = 1; c <= 4; c++) {
      const cell = r.getCell(c);
      cell.border = THIN_BORDER;
      cell.font = { name: 'Calibri', size: 10, bold: c === 1 || c === 3 };
      if (typeof cell.value === 'number') cell.numFmt = '#,##0';
      if (fill && (c === 2 || c === 3)) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };
      }
    }
  }

  wsSummary.addRow([]);
  const facHdr = wsSummary.addRow([
    'Factory',
    'Total DC#',
    'Matched',
    'Mismatched',
    'Missing',
    'Factory Qty',
    'Source Qty',
    'Difference',
  ]);
  styleHeaderRow(facHdr, 8, PALETTE.navyMid);
  for (const f of result.summary.factorySummaries) {
    const r = wsSummary.addRow([
      f.factoryName,
      f.totalDcs,
      f.matchedDcs,
      f.mismatchedDcs,
      f.missingDcs,
      f.factoryTotal,
      f.sourceTotal,
      f.totalDiff,
    ]);
    for (let c = 1; c <= 8; c++) {
      const cell = r.getCell(c);
      cell.border = THIN_BORDER;
      if (c >= 2) cell.numFmt = '#,##0';
      if (c === 8 && f.totalDiff !== 0) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.redFill } };
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: PALETTE.redText } };
      }
    }
  }

  wsSummary.addRow([]);
  const pgHdr = wsSummary.addRow([
    'PG#',
    'Factories',
    'Total DC#',
    'Matched',
    'Mismatched',
    'Missing',
    'Factory Qty',
    'Source Qty',
    'Difference',
  ]);
  styleHeaderRow(pgHdr, 9, PALETTE.navyMid);
  for (const p of result.summary.pgSummaries) {
    const r = wsSummary.addRow([
      p.pgNumber,
      p.factoryNames.join(', '),
      p.totalDcs,
      p.matchedDcs,
      p.mismatchedDcs,
      p.missingDcs,
      p.factoryTotal,
      p.sourceTotal,
      p.totalDiff,
    ]);
    for (let c = 1; c <= 9; c++) {
      const cell = r.getCell(c);
      cell.border = THIN_BORDER;
      if (c >= 3) cell.numFmt = '#,##0';
      if (c === 9 && p.totalDiff !== 0) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.redFill } };
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: PALETTE.redText } };
      }
    }
  }

  wsSummary.columns = [
    { width: 32 },
    { width: 20 },
    { width: 20 },
    { width: 38 },
    { width: 14 },
    { width: 16 },
    { width: 16 },
    { width: 16 },
    { width: 16 },
  ];

  // =========================================================================
  // SHEET 2: DC# COMPARISON
  // =========================================================================
  const wsDc = wb.addWorksheet('DC# Comparison', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  const dcColumns: string[] = [
    'Factory',
    'PG#',
    'DC#',
    'Factory Date',
    'Source Date',
    'Date Match',
  ];
  for (const sz of sizes) {
    dcColumns.push(`${sz} (Fac)`, `${sz} (Src)`, `${sz} (Diff)`);
  }
  dcColumns.push(
    'Factory Total',
    'Source Total',
    'Total Diff',
    'Status',
    'Discrepancy Flags',
    'Factory Cell Ref',
    'Source Ref'
  );

  const dcHdrRow = wsDc.addRow(dcColumns);
  styleHeaderRow(dcHdrRow, dcColumns.length, PALETTE.navy);

  for (const row of scopedRows) {
    const sc = getStatusColors(row.overallStatus);
    const sizeCells: Array<number | string> = [];
    for (const sz of sizes) {
      const cmp = row.sizeComparisons.find((c) => c.sizeKey === sz);
      sizeCells.push(cmp?.factoryQty ?? 0, cmp?.sourceQty ?? 0, cmp?.diff ?? 0);
    }

    const values: Array<string | number> = [
      row.factoryName,
      row.pgNumber,
      row.dcNumber,
      row.factoryDateDisplay || '—',
      row.sourceDateDisplay || '—',
      row.missingSide ? 'N/A' : row.dateMatch ? 'MATCH' : 'MISMATCH',
      ...sizeCells,
      row.factoryTotal,
      row.sourceTotal,
      row.totalDiff,
      sc.label,
      row.discrepancyTypes.join(', ') || 'None',
      row.factoryMatchedRows.map((f) => `${f.sheetName}!${f.dcCellRef}`).join('; ') || '—',
      row.sourceMatchedRows.map((s) => s.sourceLabel).join('; ') || '—',
    ];

    const xlRow = wsDc.addRow(values);
    const sizeStartCol = 7;
    const totalStartCol = sizeStartCol + sizes.length * 3;
    const statusCol = totalStartCol + 3;

    for (let c = 1; c <= values.length; c++) {
      const cell = xlRow.getCell(c);
      cell.border = THIN_BORDER;
      cell.font = { name: 'Calibri', size: 10 };
      if (typeof cell.value === 'number') cell.numFmt = '#,##0';
    }

    // Highlight date mismatch cell
    if (!row.missingSide && !row.dateMatch) {
      const dCell = xlRow.getCell(6);
      dCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.yellowFill } };
      dCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: PALETTE.yellowText } };
    }

    // Highlight per-size diff cells
    for (let sIdx = 0; sIdx < sizes.length; sIdx++) {
      const cmp = row.sizeComparisons.find((c) => c.sizeKey === sizes[sIdx]);
      const diffCol = sizeStartCol + sIdx * 3 + 2;
      const diffCell = xlRow.getCell(diffCol);
      if (cmp && cmp.status === 'MISMATCHED') {
        diffCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.redFill } };
        diffCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: PALETTE.redText } };
      } else if (cmp && cmp.status === 'UNMAPPED_SIZE') {
        diffCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.orangeFill } };
      }
    }

    // Highlight total diff & status cells
    const totalDiffCell = xlRow.getCell(totalStartCol + 2);
    if (row.totalDiff !== 0) {
      totalDiffCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.redFill } };
      totalDiffCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: PALETTE.redText } };
    }

    const stCell = xlRow.getCell(statusCol);
    stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: sc.fill } };
    stCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: sc.text } };
  }

  wsDc.columns = dcColumns.map((col, idx) => ({
    width:
      idx <= 1 ? 16 : idx === 2 ? 13 : idx <= 5 ? 14 : col.includes('Ref') ? 26 : col === 'Discrepancy Flags' ? 24 : 12,
  }));

  // =========================================================================
  // SHEET 3: SIZE-WISE COMPARISON
  // =========================================================================
  const wsSize = wb.addWorksheet('Size-Wise Comparison', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  const sizeHdr = wsSize.addRow([
    'Factory',
    'PG#',
    'DC#',
    'Date (Factory / Source)',
    'Size',
    'Factory Qty',
    'Source Qty',
    'Difference (Fac - Src)',
    'Size Status',
    'Factory Cell Ref',
    'Source Ref',
  ]);
  styleHeaderRow(sizeHdr, 11, PALETTE.emeraldDark);

  for (const row of scopedRows) {
    for (const cmp of row.sizeComparisons) {
      const r = wsSize.addRow([
        row.factoryName,
        row.pgNumber,
        row.dcNumber,
        `${row.factoryDateDisplay || '—'} / ${row.sourceDateDisplay || '—'}`,
        cmp.sizeKey,
        cmp.factoryQty ?? 0,
        cmp.sourceQty ?? 0,
        cmp.diff ?? 0,
        cmp.status,
        cmp.factoryCellRef || '—',
        cmp.sourceCellRef || '—',
      ]);
      for (let c = 1; c <= 11; c++) {
        const cell = r.getCell(c);
        cell.border = THIN_BORDER;
        if (c >= 6 && c <= 8) cell.numFmt = '#,##0';
      }
      const stCell = r.getCell(9);
      const diffCell = r.getCell(8);
      if (cmp.status === 'MATCHED') {
        stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.greenFill } };
        stCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: PALETTE.greenText } };
      } else if (cmp.status === 'MISMATCHED') {
        stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.redFill } };
        stCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: PALETTE.redText } };
        diffCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.redFill } };
        diffCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: PALETTE.redText } };
      } else if (cmp.status === 'MISSING_FACTORY' || cmp.status === 'MISSING_SOURCE') {
        stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.yellowFill } };
        stCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: PALETTE.yellowText } };
      } else {
        stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.orangeFill } };
        stCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: PALETTE.orangeText } };
      }
    }
  }
  wsSize.columns = [
    { width: 14 },
    { width: 14 },
    { width: 12 },
    { width: 24 },
    { width: 12 },
    { width: 13 },
    { width: 13 },
    { width: 18 },
    { width: 18 },
    { width: 24 },
    { width: 24 },
  ];

  // =========================================================================
  // SHEET 4: DISCREPANCY DETAILS
  // =========================================================================
  const wsDisc = wb.addWorksheet('Discrepancy Details', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  const discHdr = wsDisc.addRow([
    'Discrepancy Type',
    'Severity',
    'Factory',
    'PG#',
    'DC#',
    'Date',
    'Size',
    'Factory Qty',
    'Source Qty',
    'Diff',
    'Factory Cell Evidence',
    'Source Evidence',
    'Detail Message',
  ]);
  styleHeaderRow(discHdr, 13, PALETTE.navyMid);

  const exportDiscs = scopedIds.size === result.rows.length ? result.discrepancies : scopedDiscrepancies;
  for (const d of exportDiscs) {
    const r = wsDisc.addRow([
      d.type,
      d.severity.toUpperCase(),
      d.factoryName,
      d.pgNumber,
      d.dcNumber,
      d.dateDisplay || '—',
      d.sizeKey || '—',
      d.factoryQty ?? '',
      d.sourceQty ?? '',
      d.diff ?? '',
      d.factoryEvidence?.cellRefs.join(', ') || '—',
      d.sourceEvidence?.fileName || '—',
      d.message,
    ]);
    for (let c = 1; c <= 13; c++) {
      const cell = r.getCell(c);
      cell.border = THIN_BORDER;
      if (typeof cell.value === 'number') cell.numFmt = '#,##0';
    }
    const sevCell = r.getCell(2);
    if (d.severity === 'error') {
      sevCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.redFill } };
      sevCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: PALETTE.redText } };
    } else if (d.severity === 'warning') {
      sevCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.orangeFill } };
      sevCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: PALETTE.orangeText } };
    } else {
      sevCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.greyFill } };
      sevCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: PALETTE.greyText } };
    }
  }
  wsDisc.columns = [
    { width: 22 },
    { width: 12 },
    { width: 14 },
    { width: 14 },
    { width: 12 },
    { width: 18 },
    { width: 11 },
    { width: 12 },
    { width: 12 },
    { width: 10 },
    { width: 26 },
    { width: 26 },
    { width: 54 },
  ];

  // =========================================================================
  // SHEET 5: TOTAL RECONCILIATION
  // =========================================================================
  const wsTotals = wb.addWorksheet('Total Reconciliation', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  const ttlHdr = wsTotals.addRow([
    'Factory',
    'PG#',
    'DC# Count',
    'Matched',
    'Mismatched',
    'Missing',
    'Factory Subtotal',
    'Source Subtotal',
    'Net Difference',
  ]);
  styleHeaderRow(ttlHdr, 9, PALETTE.navy);

  const groupedTotals = new Map<
    string,
    {
      factoryName: string;
      pgNumber: string;
      dcCount: number;
      matched: number;
      mismatched: number;
      missing: number;
      factoryTotal: number;
      sourceTotal: number;
    }
  >();

  for (const row of scopedRows) {
    const k = `${row.factoryName}::${row.pgNumber}`;
    const cur = groupedTotals.get(k) || {
      factoryName: row.factoryName,
      pgNumber: row.pgNumber,
      dcCount: 0,
      matched: 0,
      mismatched: 0,
      missing: 0,
      factoryTotal: 0,
      sourceTotal: 0,
    };
    cur.dcCount += 1;
    if (row.overallStatus === 'MATCHED') cur.matched += 1;
    if (row.overallStatus === 'MISMATCHED') cur.mismatched += 1;
    if (row.overallStatus === 'MISSING') cur.missing += 1;
    cur.factoryTotal += row.factoryTotal;
    cur.sourceTotal += row.sourceTotal;
    groupedTotals.set(k, cur);
  }

  let dataRowCount = 0;
  for (const g of groupedTotals.values()) {
    dataRowCount++;
    const rIdx = dataRowCount + 1;
    const r = wsTotals.addRow([
      g.factoryName,
      g.pgNumber,
      g.dcCount,
      g.matched,
      g.mismatched,
      g.missing,
      g.factoryTotal,
      g.sourceTotal,
      { formula: `G${rIdx}-H${rIdx}`, result: g.factoryTotal - g.sourceTotal },
    ]);
    for (let c = 1; c <= 9; c++) {
      const cell = r.getCell(c);
      cell.border = THIN_BORDER;
      if (c >= 3) cell.numFmt = '#,##0';
    }
  }

  const grandRowIdx = dataRowCount + 2;
  const lastDataIdx = Math.max(2, dataRowCount + 1);
  const grandRow = wsTotals.addRow([
    'GRAND TOTAL (RECONCILED)',
    '',
    dataRowCount > 0 ? { formula: `SUM(C2:C${lastDataIdx})`, result: scopedRows.length } : 0,
    dataRowCount > 0
      ? {
          formula: `SUM(D2:D${lastDataIdx})`,
          result: scopedRows.filter((r) => r.overallStatus === 'MATCHED').length,
        }
      : 0,
    dataRowCount > 0
      ? {
          formula: `SUM(E2:E${lastDataIdx})`,
          result: scopedRows.filter((r) => r.overallStatus === 'MISMATCHED').length,
        }
      : 0,
    dataRowCount > 0
      ? {
          formula: `SUM(F2:F${lastDataIdx})`,
          result: scopedRows.filter((r) => r.overallStatus === 'MISSING').length,
        }
      : 0,
    dataRowCount > 0 ? { formula: `SUM(G2:G${lastDataIdx})`, result: scopedFactoryTotal } : 0,
    dataRowCount > 0 ? { formula: `SUM(H2:H${lastDataIdx})`, result: scopedSourceTotal } : 0,
    dataRowCount > 0
      ? { formula: `G${grandRowIdx}-H${grandRowIdx}`, result: scopedFactoryTotal - scopedSourceTotal }
      : 0,
  ]);
  for (let c = 1; c <= 9; c++) {
    const cell = grandRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PALETTE.slateBg } };
    cell.font = { name: 'Calibri', size: 11, bold: true };
    cell.border = THIN_BORDER;
    if (c >= 3) cell.numFmt = '#,##0';
  }

  wsTotals.columns = [
    { width: 24 },
    { width: 16 },
    { width: 12 },
    { width: 12 },
    { width: 12 },
    { width: 12 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
  ];

  const out = await wb.xlsx.writeBuffer();
  return new Uint8Array(out as ArrayBuffer);
}

export async function downloadDcReconciliationWorkbook(
  result: DcReconciliationResult,
  options: DcExportOptions = { scope: 'full' }
): Promise<void> {
  const bytes = await buildDcReconciliationWorkbookBuffer(result, options);
  const blob = new Blob([bytes.buffer as ArrayBuffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const today = new Date().toISOString().slice(0, 10);
  const suffix = options.scope === 'factory' && options.factoryFilter && options.factoryFilter !== 'ALL'
    ? `factory_${options.factoryFilter.replace(/\s+/g, '_')}`
    : options.scope === 'pg' && options.pgFilter && options.pgFilter !== 'ALL'
      ? `pg_${options.pgFilter.replace(/[^A-Za-z0-9]/g, '')}`
      : options.scope;
  a.href = url;
  a.download = `sheetlens_dc_reconciliation_${suffix}_${today}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

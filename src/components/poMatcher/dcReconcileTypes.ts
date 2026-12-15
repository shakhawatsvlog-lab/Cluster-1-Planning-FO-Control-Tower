import type { PoMatcherLang } from './poMatcherTypes.ts';

export type OcrConfidence = 'high' | 'medium' | 'low';

export type ReconcileRowStatus =
  | 'MATCHED'
  | 'MISMATCHED'
  | 'MISSING'
  | 'DATE_MISMATCH'
  | 'DUPLICATE_DC'
  | 'NEEDS_REVIEW';

export type DiscrepancyType =
  | 'SIZE_QTY_MISMATCH'
  | 'MISSING_IN_FACTORY'
  | 'MISSING_IN_SOURCE'
  | 'DATE_MISMATCH'
  | 'DUPLICATE_DC'
  | 'SIZE_COLUMN_MISMATCH'
  | 'TOTAL_QTY_MISMATCH'
  | 'NEEDS_REVIEW';

export type DcFilterTab =
  | 'ALL'
  | 'MATCHED'
  | 'MISMATCHED'
  | 'MISSING'
  | 'DATE_MISMATCH'
  | 'DUPLICATE_DC';

export type DcExportScope =
  | 'full'
  | 'mismatched'
  | 'matched'
  | 'factory'
  | 'pg'
  | 'dc_detailed';

export interface FactoryDcRow {
  id: string;
  fileId: string;
  fileName: string;
  sheetName: string;
  blockId: string;
  factoryName: string;
  factoryNormalized: string;
  pgNumber: string;
  pgNormalized: string;
  dcNumber: string;
  dcNormalized: string;
  rawDate: string;
  dateIso: string;
  monthDayKey: string;
  dateDisplay: string;
  dateYearInferred: string;
  dateAmbiguous: boolean;
  rawRowIndex: number; // 0-based row in sheet.rawRows
  rowNumber: number; // 1-based Excel row
  dcCellRef: string;
  dateCellRef: string;
  totalCellRef: string;
  sizeCellRefs: Record<string, string>;
  sizeQtys: Record<string, number>;
  detectedSizes: string[];
  reportedTotal: number | null;
  computedTotal: number;
}

export interface FactoryDcSection {
  blockId: string;
  fileId: string;
  fileName: string;
  sheetName: string;
  factoryName: string;
  factoryNormalized: string;
  pgNumber: string;
  pgNormalized: string;
  headerRowIndex: number; // 0-based
  colStart: number;
  colEnd: number;
  sizeColumns: string[];
  rowCount: number;
  totalQty: number;
  yearContext: string;
}

export interface FactoryDcSheetTab {
  sheetName: string;
  rawRows: string[][];
  sections: FactoryDcSection[];
  rows: FactoryDcRow[];
}

export interface FactoryDcWorkbook {
  id: string;
  fileName: string;
  inferredFactory: string;
  yearHint: string;
  sheets: FactoryDcSheetTab[];
  sections: FactoryDcSection[];
  rows: FactoryDcRow[];
  sizeColumns: string[];
  totalRows: number;
  totalQty: number;
}

export interface SourceDcImageFile {
  id: string;
  fileName: string;
  mimeType: string;
  dataUrl: string;
  rotationDeg: number;
  zoom: number;
  status: 'pending' | 'scanning' | 'done' | 'error';
  errorMessage?: string;
  detectedFactory: string;
  detectedPg: string;
  detectedYearHint: string;
  detectedSizeHeadings: string[];
  extractedCount: number;
}

export interface SourceDcRecord {
  id: string;
  sourceType: 'excel' | 'image' | 'manual';
  sourceLabel: string;
  imageId?: string;
  sheetName?: string;
  rowNumber?: number;
  cellRefs?: Record<string, string>;
  factoryName: string;
  factoryNormalized: string;
  pgNumber: string;
  pgNormalized: string;
  dcNumber: string;
  dcNormalized: string;
  rawDate: string;
  dateIso: string;
  monthDayKey: string;
  dateDisplay: string;
  dateAmbiguous: boolean;
  sizeQtys: Record<string, number>;
  computedTotal: number;
  confidence: OcrConfidence;
  needsReview: boolean;
  uncertainReason?: string;
}

export interface SizeMappingEntry {
  sourceSize: string;
  factorySize: string | null;
  autoMatched: boolean;
  confirmed: boolean;
  matchKind: 'exact' | 'normalized' | 'manual' | 'unmapped';
}

export interface DcSizeComparison {
  sizeKey: string;
  factorySizeLabel: string;
  sourceSizeLabel: string;
  factoryQty: number | null;
  sourceQty: number | null;
  diff: number | null;
  status: 'MATCHED' | 'MISMATCHED' | 'MISSING_FACTORY' | 'MISSING_SOURCE' | 'UNMAPPED_SIZE';
  factoryCellRef?: string;
  sourceCellRef?: string;
}

export interface DcEvidenceRef {
  side: 'factory' | 'source';
  fileName: string;
  sheetName?: string;
  rowNumber?: number;
  cellRefs: string[];
  imageId?: string;
  rawDate?: string;
  dcNumber?: string;
  totalQty?: number;
}

export interface DcDiscrepancyItem {
  id: string;
  type: DiscrepancyType;
  severity: 'error' | 'warning' | 'review';
  factoryName: string;
  pgNumber: string;
  dcNumber: string;
  dateDisplay: string;
  sizeKey?: string;
  factoryQty?: number | null;
  sourceQty?: number | null;
  diff?: number | null;
  message: string;
  factoryEvidence?: DcEvidenceRef;
  sourceEvidence?: DcEvidenceRef;
}

export interface DcReconciliationRow {
  id: string;
  factoryName: string;
  factoryNormalized: string;
  pgNumber: string;
  pgNormalized: string;
  dcNumber: string;
  dcNormalized: string;
  factoryDateDisplay: string;
  factoryDateIso: string;
  sourceDateDisplay: string;
  sourceDateIso: string;
  dateMatch: boolean;
  overallStatus: ReconcileRowStatus;
  discrepancyTypes: DiscrepancyType[];
  sizeComparisons: DcSizeComparison[];
  factoryTotal: number;
  sourceTotal: number;
  totalDiff: number;
  factoryMatchedRows: FactoryDcRow[];
  sourceMatchedRows: SourceDcRecord[];
  discrepancies: DcDiscrepancyItem[];
  needsReview: boolean;
  duplicateCountFactory: number;
  duplicateCountSource: number;
  missingSide?: 'factory' | 'source' | null;
}

export interface DcFactorySummaryMetric {
  factoryName: string;
  totalDcs: number;
  matchedDcs: number;
  mismatchedDcs: number;
  missingDcs: number;
  factoryTotal: number;
  sourceTotal: number;
  totalDiff: number;
}

export interface DcPgSummaryMetric {
  pgNumber: string;
  factoryNames: string[];
  totalDcs: number;
  matchedDcs: number;
  mismatchedDcs: number;
  missingDcs: number;
  factoryTotal: number;
  sourceTotal: number;
  totalDiff: number;
}

export interface DcReconciliationSummary {
  totalDcRecords: number;
  matchedCount: number;
  mismatchedCount: number;
  missingCount: number;
  missingInFactoryCount: number;
  missingInSourceCount: number;
  dateMismatchCount: number;
  duplicateDcCount: number;
  needsReviewCount: number;
  sizeColumnMismatchCount: number;
  totalQtyWarningCount: number;
  grandFactoryTotal: number;
  grandSourceTotal: number;
  grandTotalDiff: number;
  reconciledRowsFactorySum: number;
  reconciledRowsSourceSum: number;
  totalsMathValid: boolean;
  factorySummaries: DcFactorySummaryMetric[];
  pgSummaries: DcPgSummaryMetric[];
  unmappedSourceSizes: string[];
  unmappedFactorySizes: string[];
}

export interface DcReconciliationResult {
  rows: DcReconciliationRow[];
  discrepancies: DcDiscrepancyItem[];
  summary: DcReconciliationSummary;
  activeSizeColumns: string[];
  sizeMappings: SizeMappingEntry[];
  generatedAtIso: string;
}

export interface DcReconcileCopy {
  modeLookupLabel: string;
  modeReconcileLabel: string;
  title: string;
  subtitle: string;
  stepFactoryTitle: string;
  stepFactoryHint: string;
  stepFactoryDrop: string;
  stepFactoryBtn: string;
  sectionsDetectedTitle: string;
  allSectionsOpt: string;
  stepSourceTitle: string;
  stepSourceHint: string;
  stepSourceDrop: string;
  stepSourcePhotoBtn: string;
  stepSourceExcelBtn: string;
  addManualRowBtn: string;
  sizeMappingTitle: string;
  sizeMappingHint: string;
  sizeMappingWarning: string;
  runReconcileBtn: string;
  rerunReconcileBtn: string;
  kpiTotalDcs: string;
  kpiMatchedDcs: string;
  kpiMismatchedDcs: string;
  kpiMissingDcs: string;
  kpiTotalDiff: string;
  filterAll: string;
  filterMatched: string;
  filterMismatched: string;
  filterMissing: string;
  filterDateMismatch: string;
  filterDuplicateDc: string;
  searchPlaceholder: string;
  exportMenuLabel: string;
  exportFull: string;
  exportMismatched: string;
  exportMatched: string;
  exportFactory: string;
  exportPg: string;
  exportDcDetailed: string;
  emptyTitle: string;
  emptyDesc: string;
  needsReviewBadge: string;
  loadSampleBtn: string;
}

export const DC_RECONCILE_COPY: Record<PoMatcherLang, DcReconcileCopy> = {
  en: {
    modeLookupLabel: 'PG# & PO Lookup',
    modeReconcileLabel: 'DC# & Size-Wise Reconciliation',
    title: 'SheetLens — DC# & Size-Wise Quantity Reconciliation Engine',
    subtitle:
      'Compare factory production summary workbooks against source Excel sheets or JPG/PNG screenshots across Factory, PG#, Date, DC#, and every garment size independently.',
    stepFactoryTitle: '1. Factory Summary Workbook(s)',
    stepFactoryHint:
      'Upload .xlsx, .xls, or .csv factory summary sheets. Supports side-by-side factory blocks, multiple PG# sections, merged cells, and repeated DC# headers.',
    stepFactoryDrop: 'Drop Factory Summary Excel workbooks here or browse',
    stepFactoryBtn: 'Select Factory Summary Excel',
    sectionsDetectedTitle: 'Detected Factory & PG# Sections',
    allSectionsOpt: 'All Detected Sections',
    stepSourceTitle: '2. Source Data (Excel Sheet or JPG/PNG Screenshots)',
    stepSourceHint:
      'Upload a source Excel/CSV sheet or JPG/PNG/WebP screenshots. AI Vision extracts PG#, Factory, Date, DC#, and size-wise quantities and flags uncertain cells for review.',
    stepSourceDrop: 'Drop Source JPG/PNG screenshots or Source Excel (.xlsx/.xls/.csv)',
    stepSourcePhotoBtn: 'Upload Source Screenshot(s)',
    stepSourceExcelBtn: 'Upload Source Excel',
    addManualRowBtn: 'Add Source DC# Row',
    sizeMappingTitle: '3. Size Column Alignment & Mapping',
    sizeMappingHint:
      'Review how Source size headings map to Factory summary size columns. Unmapped columns will never be silently merged.',
    sizeMappingWarning: 'Size column mismatch detected — confirm mapping before combining.',
    runReconcileBtn: 'RUN RECONCILIATION',
    rerunReconcileBtn: 'RE-RUN RECONCILIATION',
    kpiTotalDcs: 'Total DC# Records',
    kpiMatchedDcs: 'Matched DC#',
    kpiMismatchedDcs: 'Mismatched DC#',
    kpiMissingDcs: 'Missing DC#',
    kpiTotalDiff: 'Total Qty Difference',
    filterAll: 'All Records',
    filterMatched: 'Matched Only',
    filterMismatched: 'Mismatched Only',
    filterMissing: 'Missing DC#',
    filterDateMismatch: 'Date Mismatch',
    filterDuplicateDc: 'Duplicate DC#',
    searchPlaceholder: 'Search Factory, PG#, DC#, Date, Size, or Status...',
    exportMenuLabel: 'Export Excel Report',
    exportFull: 'Full Reconciliation Report (.xlsx)',
    exportMismatched: 'Mismatched Records Only (.xlsx)',
    exportMatched: 'Matched Records Only (.xlsx)',
    exportFactory: 'Factory-Wise Report (.xlsx)',
    exportPg: 'PG#-Wise Report (.xlsx)',
    exportDcDetailed: 'DC#-Wise Detailed Report (.xlsx)',
    emptyTitle: 'Ready to Reconcile DC# & Size Quantities',
    emptyDesc:
      'Upload your Factory Summary Workbook in Step 1, upload a Source Excel or Screenshot in Step 2 (or click Load Sample Data), verify size columns, and click RUN RECONCILIATION.',
    needsReviewBadge: 'NEEDS REVIEW',
    loadSampleBtn: 'Load Sample DC# Data',
  },
  bn: {
    modeLookupLabel: 'PG# এবং PO খোঁজা',
    modeReconcileLabel: 'DC# ও সাইজ-ভিত্তিক মিল',
    title: 'SheetLens — DC# ও সাইজ-ভিত্তিক পরিমাণ রিকনসিলিয়েশন ইঞ্জিন',
    subtitle:
      'ফ্যাক্টরি সামারি Excel-এর সাথে সোর্স Excel বা JPG/PNG স্ক্রিনশট মিলিয়ে Factory, PG#, তারিখ, DC# এবং প্রতিটি সাইজের সংখ্যার পার্থক্য বের করুন।',
    stepFactoryTitle: '১. ফ্যাক্টরি সামারি ওয়ার্কবুক',
    stepFactoryHint:
      'পাশাপাশি থাকা একাধিক ফ্যাক্টরি ব্লক, একাধিক PG# সেকশন, মার্জড সেল ও পুনরাবৃত্তি হওয়া DC# হেডার স্বয়ংক্রিয়ভাবে পড়ে নেয়।',
    stepFactoryDrop: 'ফ্যাক্টরি সামারি Excel এখানে দিন বা ফাইল নির্বাচন করুন',
    stepFactoryBtn: 'ফ্যাক্টরি সামারি Excel দিন',
    sectionsDetectedTitle: 'শনাক্তকৃত ফ্যাক্টরি ও PG# সেকশন',
    allSectionsOpt: 'সব সেকশন',
    stepSourceTitle: '২. সোর্স ডাটা (Excel বা JPG/PNG স্ক্রিনশট)',
    stepSourceHint:
      'সোর্স Excel বা JPG/PNG স্ক্রিনশট আপলোড করুন। অস্পষ্ট DC# বা সংখ্যা হলে NEEDS REVIEW চিহ্নিত হবে।',
    stepSourceDrop: 'সোর্স JPG/PNG ছবি বা সোর্স Excel এখানে ছাড়ুন',
    stepSourcePhotoBtn: 'সোর্স স্ক্রিনশট আপলোড',
    stepSourceExcelBtn: 'সোর্স Excel আপলোড',
    addManualRowBtn: 'নতুন DC# সারি যোগ করুন',
    sizeMappingTitle: '৩. সাইজ কলাম ম্যাপিং',
    sizeMappingHint:
      'সোর্সের সাইজ হেডিংগুলোর সাথে ফ্যাক্টরির সাইজ কলামের মিল যাচাই করুন।',
    sizeMappingWarning: 'সাইজ কলামের নামে অমিল পাওয়া গেছে — নিশ্চিত করে ম্যাপিং করুন।',
    runReconcileBtn: 'RUN RECONCILIATION',
    rerunReconcileBtn: 'পুনরায় রিকনসাইল করুন',
    kpiTotalDcs: 'মোট DC# রেকর্ড',
    kpiMatchedDcs: 'মিল হয়েছে (Matched)',
    kpiMismatchedDcs: 'অমিল (Mismatched)',
    kpiMissingDcs: 'হারানো (Missing)',
    kpiTotalDiff: 'মোট পরিমাণ পার্থক্য',
    filterAll: 'সব রেকর্ড',
    filterMatched: 'শুধু মিল (Matched)',
    filterMismatched: 'শুধু অমিল (Mismatched)',
    filterMissing: 'Missing DC#',
    filterDateMismatch: 'তারিখের অমিল',
    filterDuplicateDc: 'ডুপ্লিকেট DC#',
    searchPlaceholder: 'Factory, PG#, DC#, তারিখ, সাইজ বা স্ট্যাটাস খুঁজুন...',
    exportMenuLabel: 'Excel রিপোর্ট ডাউনলোড',
    exportFull: 'সম্পূর্ণ রিকনসিলিয়েশন রিপোর্ট (.xlsx)',
    exportMismatched: 'শুধু অমিল রেকর্ড (.xlsx)',
    exportMatched: 'শুধু মিল রেকর্ড (.xlsx)',
    exportFactory: 'ফ্যাক্টরি-ভিত্তিক রিপোর্ট (.xlsx)',
    exportPg: 'PG#-ভিত্তিক রিপোর্ট (.xlsx)',
    exportDcDetailed: 'DC#-ভিত্তিক বিস্তারিত রিপোর্ট (.xlsx)',
    emptyTitle: 'DC# ও সাইজ রিকনসিলিয়েশনের জন্য প্রস্তুত',
    emptyDesc:
      'ধাপ ১-এ ফ্যাক্টরি সামারি Excel এবং ধাপ ২-এ সোর্স Excel বা স্ক্রিনশট দিন (অথবা Sample Data লোড করুন), তারপর RUN RECONCILIATION চাপুন।',
    needsReviewBadge: 'NEEDS REVIEW',
    loadSampleBtn: 'নমুনা DC# ডাটা লোড',
  },
};

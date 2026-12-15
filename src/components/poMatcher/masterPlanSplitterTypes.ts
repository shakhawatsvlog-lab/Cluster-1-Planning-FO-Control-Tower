export type SplitFactoryTarget = 'ALEX 1' | 'ALEX 3' | 'ALEX 5' | 'ALEX 12';

export const SPLIT_FACTORY_TARGETS: SplitFactoryTarget[] = [
  'ALEX 1',
  'ALEX 3',
  'ALEX 5',
  'ALEX 12',
];

export interface SplitterSheetAnalysis {
  sheetName: string;
  sheetPath: string;
  sheetId: string;
  isPlanSheet: boolean;
  factoriesFound: SplitFactoryTarget[];
  zonesByFactory: Record<SplitFactoryTarget, string[]>;
  rowCount: number;
  colCount: number;
  mergeCount: number;
  formulaCount: number;
  hasDrawings: boolean;
  hasPivotTables: boolean;
  hasConditionalFormatting: boolean;
}

export interface SplitValidationChecks {
  layoutUnchanged: boolean;
  remainingFactoryDataValid: boolean;
  zonesPreserved: boolean;
  planningValuesUnaltered: boolean;
  noRowOrColShifted: boolean;
  formulasAndFormattingUnchanged: boolean;
  calcChainConsistent: boolean;
  printSetupConfigured: boolean;
  printAreaValid: boolean;
  fileNameValid: boolean;
  planStartsAtA10: boolean;
}

export interface PrintSetupSheetSummary {
  sheetName: string;
  fitToPage: boolean;
  fitToWidth: number;
  fitToHeight: number;
  orientation: string;
  paperSizeCode: string;
  paperSizeLabel: string;
  horizontalCentered: boolean;
  printArea: string;
  printTitles: string | null;
}

export interface WorkbookDateCandidate {
  dateIso: string; // YYYY-MM-DD
  formatted: string; // DD-MMM-YYYY
  label: string;
  sourceRef: string;
}

export interface WorkbookDateInspectionResult {
  status: 'detected' | 'needs_confirmation';
  detectedDateIso: string | null;
  detectedDateFormatted: string | null;
  sourceHint: string | null;
  candidateDates: WorkbookDateCandidate[];
  reason: string | null;
}

export interface MasterPlanSplitOptions {
  confirmedDateIso: string;
  dateSourceHint?: string;
  paperSizeMode?: 'A3' | 'preserve';
}

export interface PreviewCellItem {
  row: number;
  col: number;
  ref: string;
  text: string;
  isFormula: boolean;
  isZoneHeader: boolean;
  isFactoryBanner: boolean;
}

export interface FactorySplitResult {
  factory: SplitFactoryTarget;
  fileName: string;
  buffer: Uint8Array;
  validationPassed: boolean;
  checks: SplitValidationChecks;
  detectedZones: string[];
  preservedCellsCount: number;
  clearedCellsCount: number;
  preservedMergesCount: number;
  preservedFormulasCount: number;
  globalHeaderRows: number[];
  originalRowRange: { startRow: number; endRow: number } | null;
  factoryRowRange: { startRow: number; endRow: number } | null;
  relocatedStartCell: string;
  printSetup: PrintSetupSheetSummary[];
  previewRows: Array<{
    rowNumber: number;
    cells: Record<number, PreviewCellItem>;
    maxCol: number;
  }>;
  errors: string[];
  limitations: string[];
}

export interface MasterPlanSplitBundle {
  sourceFileName: string;
  sourceByteLength: number;
  planDateIso: string;
  planDateFormatted: string;
  dateSourceHint: string;
  planSheets: SplitterSheetAnalysis[];
  otherSheets: string[];
  globalLimitations: string[];
  results: Record<SplitFactoryTarget, FactorySplitResult>;
}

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
  factoryRowRange: { startRow: number; endRow: number } | null;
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
  planSheets: SplitterSheetAnalysis[];
  otherSheets: string[];
  globalLimitations: string[];
  results: Record<SplitFactoryTarget, FactorySplitResult>;
}

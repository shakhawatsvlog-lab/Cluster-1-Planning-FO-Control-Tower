import type {
  DailyCuttingEntry,
  MasterPlanMeta,
  PlanningRecord,
  PlanningRuleOptions,
} from '../shared/plannerTypes.ts';
import {
  buildFoFollowupWorkbookBytes,
  buildPlanningWorkbookBytes,
  buildSelectedFoSummaryBoxWorkbookBytes,
  buildSelectedUpcomingFoWorkbookBytes,
  type SelectedFoSummaryBoxRow,
} from '../shared/xlsxWorkbookCore.ts';
import type { FoFollowupRecord } from '../shared/foFollowupTypes.ts';

export const XLSX_MIME_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

export function bytesToXlsxBlob(bytes: Uint8Array): Blob {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return new Blob([copy.buffer], { type: XLSX_MIME_TYPE });
}

export function triggerXlsxBlobDownload(blob: Blob, filename: string): void {
  const objectUrl = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = objectUrl;
  link.download = filename;
  link.style.display = 'none';
  document.body.appendChild(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(objectUrl), 1500);
}

export async function createPlanningWorkbookBlob(
  meta: MasterPlanMeta,
  records: PlanningRecord[],
  referenceDateIso: string,
  cuttingEntries: DailyCuttingEntry[] = [],
  ruleOptions: PlanningRuleOptions = {}
): Promise<Blob> {
  const bytes = await buildPlanningWorkbookBytes(
    meta,
    records,
    referenceDateIso,
    cuttingEntries,
    ruleOptions
  );
  return bytesToXlsxBlob(bytes);
}

export async function createSelectedUpcomingFoWorkbookBlob(params: {
  meta: MasterPlanMeta;
  records: PlanningRecord[];
  cuttingEntries?: DailyCuttingEntry[];
  referenceDateIso: string;
  exportDateIso?: string;
  selectedRecordIds?: string[];
  ruleOptions?: PlanningRuleOptions;
}): Promise<Blob> {
  const bytes = await buildSelectedUpcomingFoWorkbookBytes(params);
  return bytesToXlsxBlob(bytes);
}

export async function createSelectedFoSummaryBoxWorkbookBlob(params: {
  masterPlanAsOf: string;
  referenceDateIso?: string;
  exportDateIso?: string;
  rows: SelectedFoSummaryBoxRow[];
}): Promise<Blob> {
  const bytes = await buildSelectedFoSummaryBoxWorkbookBytes(params);
  return bytesToXlsxBlob(bytes);
}

export async function createFoFollowupWorkbookBlob(params: {
  items: FoFollowupRecord[];
  referenceDateIso: string;
  activeFilterLabel?: string;
}): Promise<Blob> {
  const bytes = await buildFoFollowupWorkbookBytes(params);
  return bytesToXlsxBlob(bytes);
}

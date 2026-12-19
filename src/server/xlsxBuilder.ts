import type {
  DailyCuttingEntry,
  MasterPlanMeta,
  PlanningRecord,
  PlanningRuleOptions,
} from '../shared/plannerTypes.ts';
import {
  buildPlanningWorkbookBytes,
  buildSelectedFoSummaryBoxWorkbookBytes,
  buildSelectedUpcomingFoWorkbookBytes,
  type SelectedFoSummaryBoxRow,
} from '../shared/xlsxWorkbookCore.ts';

export type { SelectedFoSummaryBoxRow };

export async function buildPlanningWorkbookBuffer(
  meta: MasterPlanMeta,
  records: PlanningRecord[],
  referenceDateIso: string,
  cuttingEntries: DailyCuttingEntry[] = [],
  ruleOptions: PlanningRuleOptions = {}
): Promise<Buffer> {
  const bytes = await buildPlanningWorkbookBytes(
    meta,
    records,
    referenceDateIso,
    cuttingEntries,
    ruleOptions
  );
  return Buffer.from(bytes);
}

export async function buildSelectedUpcomingFoWorkbookBuffer(params: {
  meta: MasterPlanMeta;
  records: PlanningRecord[];
  cuttingEntries?: DailyCuttingEntry[];
  referenceDateIso: string;
  exportDateIso?: string;
  selectedRecordIds?: string[];
  ruleOptions?: PlanningRuleOptions;
}): Promise<Buffer> {
  const bytes = await buildSelectedUpcomingFoWorkbookBytes(params);
  return Buffer.from(bytes);
}

export async function buildSelectedFoSummaryBoxWorkbookBuffer(params: {
  masterPlanAsOf: string;
  referenceDateIso?: string;
  exportDateIso?: string;
  rows: SelectedFoSummaryBoxRow[];
}): Promise<Buffer> {
  const bytes = await buildSelectedFoSummaryBoxWorkbookBytes(params);
  return Buffer.from(bytes);
}

import {
  columnGroupMoveLines,
  type IntendedTrait,
  isColumnDeletion,
  isSheetTrait,
  isTabDeletion,
  isTableDeletion,
  type PlannedColumnGroupMove,
  subjectOf,
  type TraitReadings,
  type TraitValue,
  traitValuesEqual,
  valueText,
} from "./SyncPlanner.ts";
import type {
  SyncPlanItem,
  SyncSendLine,
  SyncSubject,
} from "./syncRunResult.ts";

export function subjectKey(subject: SyncSubject): string {
  return JSON.stringify(subject);
}

// A filter callback keeping the sent subjects the refetch didn't show Sheets keeping another value for.
export function hasLanded(
  didntLand: SyncSendLine[],
): (subject: SyncSubject) => boolean {
  const didntLandKeys = new Set(
    didntLand.map(({ subject }) => subjectKey(subject)),
  );
  return (subject) => !didntLandKeys.has(subjectKey(subject));
}

// The sent sheet traits the refetch shows Sheets kept another value for, worded as the plan item plus what stayed.
export function didntLandOf({
  sentTraits,
  plan,
  live,
}: {
  sentTraits: IntendedTrait[];
  plan: SyncPlanItem[];
  live: TraitReadings;
}): SyncSendLine[] {
  const whatBySubject = new Map(
    plan.map(({ subject, what }) => [subjectKey(subject), what]),
  );
  return sentTraits.filter(isSheetTrait).flatMap((intended): SyncSendLine[] => {
    const kept = keptValue(intended, live);
    if (traitValuesEqual(intended.value, kept)) return [];
    const subject = subjectOf(intended);
    const what = whatBySubject.get(subjectKey(subject));
    if (what === undefined) return [];
    return [{ subject, what: `${what}; Sheets kept ${valueText(kept)}` }];
  });
}

// The sent `moves` groups the refetch doesn't show in place.
export function groupMovesDidntLand(
  groupMoves: PlannedColumnGroupMove[],
  live: TraitReadings,
): SyncSendLine[] {
  return groupMoves.flatMap((group) => {
    if (columnGroupMoveLines.isInPlace(group, live)) return [];
    const { subject, what } = columnGroupMoveLines.sendLine(group);
    return [{ subject, what: `${what}; Sheets kept another order` }];
  });
}

function keptValue(
  intended: IntendedTrait,
  live: TraitReadings,
): TraitValue | undefined {
  // A deletion keeps no trait on the sheet: it landed when its tab, Table or column is gone.
  if (intended.kind === "tab") {
    if (isTabDeletion(intended)) return live.tabs[intended.tab] === undefined;
    return live.tabs[intended.tab]?.[intended.trait];
  }
  const table = live.tables[intended.table];
  if (isTableDeletion(intended)) return table === undefined;
  if (intended.kind === "table") return table?.traits[intended.trait];
  const column = table?.columns[intended.column];
  if (isColumnDeletion(intended)) return column === undefined;
  return column?.[intended.trait];
}

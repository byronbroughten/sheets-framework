import { type IdNameMapGeneric, tableIdsByName } from "./idNameMapTypes.ts";
import type { PlanReadings, TraitReadings } from "./SyncPlanner.ts";
import {
  entriesOf,
  type WideAlterations,
} from "./SyncPlanner/wideAlterations.ts";
import {
  anchorTableKeyOf,
  previousAnchorTableIdOf,
} from "./tableConfigsTypes.ts";

// A companion Table and its anchor Table, by Table ID, as the companion's config records it.
export interface TablePairing {
  companionTableId: string;
  anchorTableId: string;
}

interface TablePairingsProps {
  alterations: WideAlterations;
  idNameMap: IdNameMapGeneric;
}

// This run's anchorTable entries, by the previous map's IDs.
export function tablePairings({
  alterations,
  idNameMap,
}: TablePairingsProps): TablePairing[] {
  const tableIds = tableIdsByName(idNameMap);
  return entriesOf(alterations.tables).flatMap(([table, { anchorTable }]) => {
    if (anchorTable === undefined) return [];
    const companionTableId = tableIds.get(table);
    const anchorTableId = tableIds.get(anchorTable);
    if (companionTableId === undefined || anchorTableId === undefined) {
      return [];
    }
    return [{ companionTableId, anchorTableId }];
  });
}

// This send's pairing, else the previous configs', so every run carries it forward.
export function anchorTableIdOf(
  tableId: string,
  pairings: TablePairing[],
): string | undefined {
  const sent = pairings.find(
    ({ companionTableId }) => companionTableId === tableId,
  );
  return sent?.anchorTableId ?? previousAnchorTableIdOf(tableId);
}

// A pairing isn't a sheet trait, so live carries the previous configs' record, as API access does.
export function withPairingReadings(
  readings: PlanReadings,
  previousIdNameMap: IdNameMapGeneric,
): PlanReadings {
  const anchorsByTable = recordedAnchors(previousIdNameMap);
  return {
    previous: withAnchors(readings.previous, anchorsByTable),
    live: withAnchors(readings.live, anchorsByTable),
  };
}

// Each recorded companion's anchor Table, both by codebase name.
export function recordedAnchors(
  previousIdNameMap: IdNameMapGeneric,
): Map<string, string> {
  return Object.values(previousIdNameMap.tables).reduce(
    (byCompanion, { name }) => {
      const anchorTable = anchorTableKeyOf(name);
      if (anchorTable !== undefined) byCompanion.set(name, anchorTable);
      return byCompanion;
    },
    new Map<string, string>(),
  );
}

function withAnchors(
  readings: TraitReadings,
  anchorsByTable: Map<string, string>,
): TraitReadings {
  const tables = { ...readings.tables };
  for (const [table, anchorTable] of anchorsByTable) {
    const reading = tables[table];
    if (reading === undefined) continue;
    tables[table] = {
      ...reading,
      traits: { ...reading.traits, anchorTable },
    };
  }
  return { ...readings, tables };
}

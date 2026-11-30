import type { ForcedTrait } from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import type {
  HeldCellItem,
  HeldColumn,
  HeldItem,
} from "./FlushClassifier/flushClassifierTypes.ts";
import type { RunReads } from "./FlushClassifier/RunReads.ts";
import { isHeldCellItem } from "./heldGroups.ts";

// A held column on a Table with an ID column, so a snapshot can key its cells by row ID.
export interface KeyableColumn extends HeldColumn {
  idColIndex: number;
}

export interface PlannedColumn {
  column: KeyableColumn;
  items: HeldCellItem[];
}

// What a send snapshot reads before one flush goes out: each held column, and the held items it can't hold.
export interface FlushSnapshotPlan {
  columns: PlannedColumn[];
  versionHistoryItems: HeldItem[];
  // How many recorded events had landed before the flush.
  landedEventCount: number;
}

export interface FlushSnapshotPlanProps {
  reads: RunReads;
  items: HeldItem[];
  // Forced traits name no cell; the first flush's plan names them once for the send.
  forcedTraits: ForcedTrait[];
  // An earlier flush judged against the same reads shifted cells, so a read column's index may name another live column: every held cell goes to version history.
  hasShiftedCells: boolean;
  landedEventCount: number;
}

export function flushSnapshotPlan({
  reads,
  items,
  forcedTraits,
  hasShiftedCells,
  landedEventCount,
}: FlushSnapshotPlanProps): FlushSnapshotPlan {
  const columns = new Map<string, PlannedColumn>();
  const versionHistoryItems: HeldItem[] = forcedTraits.map((trait) => ({
    kind: "forcedTrait",
    trait,
  }));
  for (const item of items) {
    if (!isHeldCellItem(item)) {
      versionHistoryItems.push(item);
      continue;
    }
    const column = hasShiftedCells ? undefined : reads.heldColumn(item.cell);
    // A snapshot keys each cell by row ID, so a Table with no ID column has no row to key it by.
    if (column === undefined || !isKeyable(column)) {
      versionHistoryItems.push(item);
      continue;
    }
    const key = columnKey(column);
    const planned = columns.get(key) ?? { column, items: [] };
    planned.items.push(item);
    columns.set(key, planned);
  }
  return {
    columns: [...columns.values()],
    versionHistoryItems,
    landedEventCount,
  };
}

function isKeyable(column: HeldColumn): column is KeyableColumn {
  return column.idColIndex !== undefined;
}

export function columnKey({
  sheetGid,
  colIndex,
}: Pick<HeldColumn, "sheetGid" | "colIndex">): string {
  return `${sheetGid}:${colIndex}`;
}

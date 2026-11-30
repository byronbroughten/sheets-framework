import type { ForcedTrait } from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import type {
  HeldCellItem,
  HeldColumn,
  HeldItem,
} from "./FlushClassifier/flushClassifierTypes.ts";
import { isHeldCellItem } from "./heldGroups.ts";
import type { ReadsBeforeFlush } from "./ReadsBeforeFlush.ts";

// A held column on a Table with an ID column, so a snapshot can key its cells by row ID.
export interface KeyableColumn extends HeldColumn {
  idColIndex: number;
}

export interface PlannedColumn {
  column: KeyableColumn;
  items: HeldCellItem[];
}

// What a send snapshot saves before one flush goes out: each held column where it stands then, the reads its cells come from, and the held items it can't hold.
export interface FlushSnapshotPlan {
  columns: PlannedColumn[];
  reads: ReadsBeforeFlush;
  versionHistoryItems: HeldItem[];
  // How many recorded events had landed before the flush.
  landedEventCount: number;
}

export interface FlushSnapshotPlanProps {
  reads: ReadsBeforeFlush;
  items: HeldItem[];
  // Forced traits name no cell; the first flush's plan names them once for the send.
  forcedTraits: ForcedTrait[];
  landedEventCount: number;
}

export function flushSnapshotPlan({
  reads,
  items,
  forcedTraits,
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
    const column = keyableColumnAtFlush(reads, item);
    if (column === undefined) {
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
    reads,
    versionHistoryItems,
    landedEventCount,
  };
}

// A held cell names its column as the run read it, so an earlier flush's shift is followed to where the column stands now.
function keyableColumnAtFlush(
  reads: ReadsBeforeFlush,
  item: HeldCellItem,
): KeyableColumn | undefined {
  const column = reads.heldColumn(item.cell);
  // A snapshot keys each cell by row ID, so a Table with no ID column has no row to key it by.
  if (column === undefined || !isKeyable(column)) return undefined;
  return reads.columnAtFlush(column);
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

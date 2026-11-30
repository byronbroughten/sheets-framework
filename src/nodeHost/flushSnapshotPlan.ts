import type { ForcedTrait } from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import type {
  GridCell,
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
    const column = reads.keyableColumnAtFlush(item.cell);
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

export function columnKey({
  sheetGid,
  colIndex,
}: Pick<HeldColumn, "sheetGid" | "colIndex">): string {
  return `${sheetGid}:${colIndex}`;
}

// The cell in a column's column-ID row, for the column at `colIndex` on the same tab.
export function columnIdCell(
  {
    sheetGid,
    columnIdRowIndex,
  }: Pick<HeldColumn, "sheetGid" | "columnIdRowIndex">,
  colIndex: number,
): GridCell {
  return { sheetGid, rowIndex: columnIdRowIndex, colIndex };
}

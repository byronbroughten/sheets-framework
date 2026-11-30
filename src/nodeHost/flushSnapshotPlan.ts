import type {
  GridCell,
  HeldCellItem,
  HeldColumn,
  HeldItem,
  RequestVerb,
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
  landedEventCount: number;
}

// A flush's held items, and the ones its plan leaves to version history.
export interface PlannedItems {
  items: HeldItem[];
  versionHistoryItems: HeldItem[];
}

export function flushSnapshotPlan({
  reads,
  items,
  landedEventCount,
}: FlushSnapshotPlanProps): FlushSnapshotPlan {
  const columns = new Map<string, PlannedColumn>();
  const versionHistoryItems: HeldItem[] = [];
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

// A column, Table or tab deletion, or a chore's row delete: restore isn't trusted to undo one yet, though the snapshot saves its cells.
const deletingVerbs: ReadonlySet<RequestVerb> = new Set<RequestVerb>([
  "deleteDimension",
  "deleteRange",
  "deleteSheet",
  "deleteTable",
]);

// The held items the plan's restore can't undo, which need the --confirm token: every item it leaves to version history, and every cell a deletion reaches.
export function unrestorableItems({
  items,
  versionHistoryItems,
}: PlannedItems): HeldItem[] {
  const versionHistory = new Set(versionHistoryItems);
  return items.filter(
    (item) =>
      versionHistory.has(item) ||
      (isHeldCellItem(item) && deletingVerbs.has(item.verb)),
  );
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

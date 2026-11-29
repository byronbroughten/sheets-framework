import type { SheetValue } from "../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type { ForcedTrait } from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import { tableLayout } from "../01_SpreadsheetSchema/tableLayout.ts";
import { ExtVal } from "./ExtVal.ts";
import type {
  CellAfter,
  GridCell,
  HeldCellChange,
  HeldCellItem,
  HeldColumn,
  HeldItem,
  JudgedFlush,
  WrittenCell,
} from "./FlushClassifier/flushClassifierTypes.ts";
import type { ReadValue, RunReads } from "./FlushClassifier/RunReads.ts";
import { isHeldCellItem } from "./heldGroups.ts";

// A value the run's reads hold, or the cell the send snapshot reads for it just before the flush.
export type CellLookup =
  { kind: "known"; value: SheetValue } | { kind: "unread"; cell: GridCell };

// What the flush leaves in a held cell, from its requests with no read: a blank where it clears the cell.
export type SnapshotAfter =
  | { kind: "value"; value: SheetValue }
  | { kind: "deleted" }
  | { kind: "unknown" };

// One held cell, keyed by its row ID and column ID once each is known.
export interface PlannedCell {
  item: HeldCellItem;
  column: HeldColumn;
  // The read cell it stands on.
  origin: GridCell;
  before: CellLookup;
  after: SnapshotAfter;
  rowId: CellLookup;
  columnId: CellLookup;
  idColumnId: CellLookup;
  // The column's head rows, its column-ID row first, so a deleted column can be recreated.
  headValues: CellLookup[];
}

// A cell the flush writes, by the read cell it stands on, and what the write leaves there.
export interface PlannedWrite {
  origin: GridCell;
  after: SnapshotAfter;
}

// What a send snapshot keeps from one flush: each held cell, the held items it can't hold, and every write, so a cell written again keeps the send's last value.
export interface FlushSnapshotPlan {
  cells: PlannedCell[];
  versionHistoryItems: HeldItem[];
  writes: PlannedWrite[];
  // The reads the origins index; a flush judged against other reads names other cells by the same indexes.
  reads: RunReads;
}

export interface FlushSnapshotPlanProps {
  reads: RunReads;
  judgedFlush: JudgedFlush;
  // Forced traits name no cell; the first flush's plan names them once for the send.
  forcedTraits: ForcedTrait[];
  // An earlier flush judged against the same reads shifted cells, so a cell read now at its read position may be another: a held cell needing a read goes to version history.
  hasShiftedCells: boolean;
}

// Every value a planned cell is kept by.
export function plannedLookups({
  before,
  rowId,
  columnId,
  idColumnId,
  headValues,
}: PlannedCell): CellLookup[] {
  return [before, rowId, columnId, idColumnId, ...headValues];
}

export function flushSnapshotPlan({
  reads,
  judgedFlush,
  forcedTraits,
  hasShiftedCells,
}: FlushSnapshotPlanProps): FlushSnapshotPlan {
  const versionHistoryItems: HeldItem[] = [
    ...forcedTraits.map((trait): HeldItem => ({ kind: "forcedTrait", trait })),
    ...judgedFlush.heldItems.filter((item) => !isHeldCellItem(item)),
  ];
  const cells: PlannedCell[] = [];
  for (const change of judgedFlush.heldCellChanges) {
    const cell = plannedCell(reads, change, judgedFlush.writtenCells);
    if (cell === undefined || (hasShiftedCells && hasUnread(cell))) {
      versionHistoryItems.push(change.item);
      continue;
    }
    cells.push(cell);
  }
  const writes = judgedFlush.writtenCells.map(({ origin, after }) => ({
    origin,
    after: snapshotAfter(after),
  }));
  return { cells, versionHistoryItems, writes, reads };
}

// Undefined where the cell's column can't be resolved from the reads, or its Table has no ID column.
function plannedCell(
  reads: RunReads,
  { item, origin, read, after }: HeldCellChange,
  writtenCells: WrittenCell[],
): PlannedCell | undefined {
  const column = reads.heldColumn(item.cell);
  const { idColIndex } = column ?? {};
  if (column === undefined || idColIndex === undefined) return undefined;
  const { sheetGid, colIndex, columnIdRowIndex } = column;
  function lookup(rowIndex: number, atCol = colIndex): CellLookup {
    return lookupOf(reads, { sheetGid, rowIndex, colIndex: atCol });
  }
  const idCell = { sheetGid, rowIndex: origin.rowIndex, colIndex: idColIndex };
  return {
    item,
    column,
    origin,
    before: lookupFrom(read, origin),
    after: snapshotAfter(after),
    rowId: rowIdLookup(lookupOf(reads, idCell), idCell, writtenCells),
    columnId: lookup(columnIdRowIndex),
    idColumnId: lookup(columnIdRowIndex, idColIndex),
    headValues: Array.from({ length: tableLayout.headerZoneDepth }, (_, row) =>
      lookup(columnIdRowIndex + row),
    ),
  };
}

function lookupOf(reads: RunReads, cell: GridCell): CellLookup {
  return lookupFrom(reads.valueAt(cell), cell);
}

function lookupFrom(read: ReadValue, cell: GridCell): CellLookup {
  if (read.kind === "unread") return { kind: "unread", cell };
  return { kind: "known", value: ExtVal.sheetValue(read.value) };
}

// A row ID read blank is the one the same flush fills, so the snapshot keys the row on it.
function rowIdLookup(
  read: CellLookup,
  idCell: GridCell,
  writtenCells: WrittenCell[],
): CellLookup {
  if (read.kind !== "known" || read.value !== "") return read;
  const filled = writtenCells.findLast(({ origin }) =>
    isSameCell(origin, idCell),
  );
  if (filled?.after.kind !== "value") return read;
  return { kind: "known", value: ExtVal.sheetValue(filled.after.value) };
}

function isSameCell(a: GridCell, b: GridCell): boolean {
  return (
    a.sheetGid === b.sheetGid &&
    a.rowIndex === b.rowIndex &&
    a.colIndex === b.colIndex
  );
}

function snapshotAfter(after: CellAfter): SnapshotAfter {
  switch (after.kind) {
    case "value":
      return { kind: "value", value: ExtVal.sheetValue(after.value) };
    case "cleared":
      return { kind: "value", value: "" };
    case "deleted":
      return { kind: "deleted" };
    case "unknown":
      return { kind: "unknown" };
    default: {
      const exhaustive: never = after;
      throw new Error(`Unknown cell after: ${JSON.stringify(exhaustive)}`);
    }
  }
}

function hasUnread(cell: PlannedCell): boolean {
  return plannedLookups(cell).some((lookup) => lookup.kind === "unread");
}

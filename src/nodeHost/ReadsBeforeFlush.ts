import type { SheetValue } from "../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type {
  ExtendedValue,
  GridCell,
  HeldColumn,
  NamedColumnCell,
} from "./FlushClassifier/flushClassifierTypes.ts";
import type { FlushTracker } from "./FlushClassifier/FlushTracker.ts";
import type { JudgedReads } from "./FlushClassifier/judgedReads.ts";
import type { RunReads } from "./FlushClassifier/RunReads.ts";
import { columnIdCell, type KeyableColumn } from "./flushSnapshotPlan.ts";

// The reads a flush was judged against, and the grid the flushes judged against them before it left, so a cell standing there just before the flush maps back to the cell the run read.
export class ReadsBeforeFlush {
  static init({ reads, tracker }: JudgedReads): ReadsBeforeFlush {
    return new ReadsBeforeFlush(reads, tracker.copy());
  }

  private reads: RunReads;
  private trackerBeforeFlush: FlushTracker;

  constructor(reads: RunReads, trackerBeforeFlush: FlushTracker) {
    this.reads = reads;
    this.trackerBeforeFlush = trackerBeforeFlush;
  }

  // A held cell names its column as the run read it, so an earlier flush's shift is followed to where the column stands now; undefined once an earlier flush split it from its column-ID cell.
  keyableColumnAtFlush(cell: NamedColumnCell): KeyableColumn | undefined {
    const column = this.reads.heldColumn(cell);
    // A snapshot keys each cell by row ID, so a Table with no ID column has no row to key it by.
    if (column === undefined || !isKeyable(column)) return undefined;
    const at = this._cellAtFlush(columnIdCell(column, column.colIndex));
    const idAt = this._cellAtFlush(columnIdCell(column, column.idColIndex));
    if (at === undefined || idAt === undefined) return undefined;
    return {
      ...column,
      colIndex: at.colIndex,
      columnIdRowIndex: at.rowIndex,
      idColIndex: idAt.colIndex,
    };
  }
  // Undefined where the reads leave its column-ID cell blank or uncovered.
  columnIdAt(column: KeyableColumn): string | undefined {
    const value = this._valueAt(columnIdCell(column, column.colIndex));
    return typeof value === "string" && value !== "" ? value : undefined;
  }
  // A column's cells just before the flush, from `top` to the tab's end and by row index, rows above it blank; undefined for a cell no read covered or an earlier flush changed, and for the whole column where no read gave the tab's size.
  cellsDown(top: GridCell): (SheetValue | undefined)[] | undefined {
    const { sheetGid, rowIndex, colIndex } = top;
    const rowCount = this.trackerBeforeFlush.bounded({
      sheetId: sheetGid,
      startColumnIndex: colIndex,
      endColumnIndex: colIndex + 1,
    })?.rows.endIndex;
    if (rowCount === undefined) return undefined;
    return Array.from({ length: rowCount }, (_, index) => {
      if (index < rowIndex) return "";
      return this._valueAt({ sheetGid, rowIndex: index, colIndex });
    });
  }

  private _cellAtFlush(cell: GridCell): GridCell | undefined {
    const now = this.trackerBeforeFlush.follow({
      sheetGid: cell.sheetGid,
      rows: { startIndex: cell.rowIndex, endIndex: cell.rowIndex + 1 },
      cols: { startIndex: cell.colIndex, endIndex: cell.colIndex + 1 },
    });
    if (now === undefined) return undefined;
    return {
      sheetGid: now.sheetGid,
      rowIndex: now.rows.startIndex,
      colIndex: now.cols.startIndex,
    };
  }
  // Once an earlier flush ran a findReplace or an unmeasured request, no read cell is known to hold what was read.
  private _valueAt(cell: GridCell): SheetValue | undefined {
    if (this.trackerBeforeFlush.hasUntoldChanges) return undefined;
    const origin = this.trackerBeforeFlush.resolve(cell);
    if (origin.kind !== "read") return undefined;
    const read = this.reads.valueAt(origin.cell);
    if (read.kind === "unread") return undefined;
    return sheetValueOf(read.value);
  }
}

function isKeyable(column: HeldColumn): column is KeyableColumn {
  return column.idColIndex !== undefined;
}

// As a FORMULA batchGet gives it; an error that isn't a formula's is left to that read.
function sheetValueOf(
  value: ExtendedValue | undefined,
): SheetValue | undefined {
  if (value === undefined) return "";
  const { formulaValue, stringValue, numberValue, boolValue } = value;
  return formulaValue ?? stringValue ?? numberValue ?? boolValue;
}

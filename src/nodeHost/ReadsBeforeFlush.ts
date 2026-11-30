import type { SheetValue } from "../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type {
  ExtendedValue,
  GridCell,
  HeldCell,
  HeldColumn,
} from "./FlushClassifier/flushClassifierTypes.ts";
import type { FlushTracker } from "./FlushClassifier/FlushTracker.ts";
import type { RunReads } from "./FlushClassifier/RunReads.ts";
import type { KeyableColumn } from "./flushSnapshotPlan.ts";

// The reads a flush was judged against, and the grid the flushes judged against them before it left, so a cell standing there just before the flush maps back to the cell the run read.
export class ReadsBeforeFlush {
  private reads: RunReads;
  private earlier: FlushTracker;
  constructor(reads: RunReads, earlier: FlushTracker) {
    this.reads = reads;
    this.earlier = earlier;
  }
  // As the run read it.
  heldColumn(cell: HeldCell): HeldColumn | undefined {
    return this.reads.heldColumn(cell);
  }
  // A column the reads name, where it stood just before the flush; undefined once an earlier flush split it from its column-ID cell.
  columnAtFlush(column: KeyableColumn): KeyableColumn | undefined {
    const { sheetGid, colIndex, idColIndex, columnIdRowIndex } = column;
    const at = this._cellAtFlush({
      sheetGid,
      rowIndex: columnIdRowIndex,
      colIndex,
    });
    const idAt = this._cellAtFlush({
      sheetGid,
      rowIndex: columnIdRowIndex,
      colIndex: idColIndex,
    });
    if (at === undefined || idAt === undefined) return undefined;
    return {
      ...column,
      colIndex: at.colIndex,
      columnIdRowIndex: at.rowIndex,
      idColIndex: idAt.colIndex,
    };
  }
  // Undefined where the reads leave its column-ID cell blank or uncovered.
  columnIdAt({
    sheetGid,
    colIndex,
    columnIdRowIndex,
  }: KeyableColumn): string | undefined {
    const value = this._valueAt({
      sheetGid,
      rowIndex: columnIdRowIndex,
      colIndex,
    });
    return typeof value === "string" && value !== "" ? value : undefined;
  }
  // A column's cells just before the flush, from `top` to the tab's end and by row index, rows above it blank; undefined for a cell no read covered or an earlier flush changed, and for the whole column where no read gave the tab's size.
  cellsDown(top: GridCell): (SheetValue | undefined)[] | undefined {
    const { sheetGid, rowIndex, colIndex } = top;
    const rowCount = this.earlier.bounded({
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
    const now = this.earlier.follow({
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
  private _valueAt(cell: GridCell): SheetValue | undefined {
    const origin = this.earlier.resolve(cell);
    if (origin.kind !== "read") return undefined;
    const read = this.reads.valueAt(origin.cell);
    if (read.kind === "unread") return undefined;
    return sheetValueOf(read.value);
  }
}

// As a FORMULA batchGet gives it; an error that isn't a formula's is left to that read.
function sheetValueOf(
  value: ExtendedValue | undefined,
): SheetValue | undefined {
  if (value === undefined) return "";
  const { formulaValue, stringValue, numberValue, boolValue } = value;
  return formulaValue ?? stringValue ?? numberValue ?? boolValue;
}

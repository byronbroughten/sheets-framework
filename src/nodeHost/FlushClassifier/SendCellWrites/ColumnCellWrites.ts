import type { SheetValue } from "../../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type {
  BoundedRange,
  CellBack,
  CellWrite,
  GridCell,
  SendGridEvent,
  TrackerLayer,
} from "../flushClassifierTypes.ts";
import { Grid } from "../Grid.ts";
import { writtenValueOf } from "./writtenValueOf.ts";

// A column as it stood when a snapshot captured it, and how many landed events came before.
export interface CapturedColumn {
  sheetGid: number;
  colIndex: number;
  columnIdRowIndex: number;
  depth: number;
}

// Keys a send's writes to one captured column by the row each cell stood on at the capture.
export class ColumnCellWrites {
  private column: CapturedColumn;
  private written: Map<number, SheetValue>;
  // What moved cells since the capture.
  private layers: TrackerLayer[];
  // Where the column's head cell stands now; undefined once a request deleted it.
  private head: GridCell | undefined;
  constructor(column: CapturedColumn) {
    this.column = column;
    this.written = new Map();
    this.layers = [];
    this.head = {
      sheetGid: column.sheetGid,
      rowIndex: column.columnIdRowIndex,
      colIndex: column.colIndex,
    };
  }
  get byRowIndex(): Map<number, SheetValue> {
    return new Map(this.written);
  }
  integrate(events: SendGridEvent[]): this {
    const { depth } = this.column;
    this._integrateBefore(events.slice(0, depth));
    for (const event of events.slice(depth)) {
      // Cells may have moved unseen, so no later write can be keyed.
      if (event.kind === "unmeasured") {
        this.written.clear();
        return this;
      }
      this._integrateSince(event);
    }
    return this;
  }
  // Writes before the capture move forward to it.
  private _integrateBefore(events: SendGridEvent[]): void {
    for (const { cell, value } of writtenBy(events)) {
      if (this._isColumnCell(cell)) this.written.set(cell.rowIndex, value);
    }
  }
  private _integrateSince(
    event: Exclude<SendGridEvent, { kind: "unmeasured" }>,
  ): void {
    switch (event.kind) {
      case "write":
        this._integrateWrites(event.writes);
        return;
      case "layer":
        this._pushLayer(event.layer);
        return;
      case "cut":
        // A cut that lifts the column's head moves the column; any other only changes what its cells hold.
        if (
          this.head !== undefined &&
          Grid.isInBounded(event.source, this.head)
        ) {
          this._pushLayer(event.layer);
        } else {
          this._integrateWrites(event.writes);
        }
        return;
      case "findReplace":
        this.written.clear();
        return;
      default: {
        const exhaustive: never = event;
        throw new Error(`Unknown grid event: ${JSON.stringify(exhaustive)}`);
      }
    }
  }
  private _integrateWrites(writes: CellWrite[]): void {
    for (const write of writes) {
      const { cell } = write;
      const captured = this._back(cell);
      if ("kind" in captured) {
        // A sorted row's write may have landed on any row of the column.
        if (captured.kind === "reordered" && this._isUnderHead(cell)) {
          this.written.clear();
        }
        continue;
      }
      if (!this._isColumnCell(captured)) continue;
      const value = writtenValueOf(write);
      if (value === undefined) {
        this.written.delete(captured.rowIndex);
      } else {
        this.written.set(captured.rowIndex, value);
      }
    }
  }
  private _back(cell: GridCell): CellBack {
    let current = cell;
    for (const layer of this.layers.toReversed()) {
      const earlier = layer.back(current);
      if ("kind" in earlier) return earlier;
      current = earlier;
    }
    return current;
  }
  private _pushLayer(layer: TrackerLayer): void {
    this.layers.push(layer);
    if (this.head !== undefined) this.head = forwardCell(this.head, layer);
  }
  private _isColumnCell({ sheetGid, colIndex }: GridCell): boolean {
    return (
      sheetGid === this.column.sheetGid && colIndex === this.column.colIndex
    );
  }
  private _isUnderHead({ sheetGid, colIndex }: GridCell): boolean {
    return this.head?.sheetGid === sheetGid && this.head.colIndex === colIndex;
  }
}

interface WrittenCell {
  cell: GridCell;
  value: SheetValue;
}

// Every cell these events wrote, where they leave it.
function writtenBy(events: SendGridEvent[]): WrittenCell[] {
  let written = new Map<string, WrittenCell>();
  for (const event of events) {
    switch (event.kind) {
      case "write":
        for (const write of event.writes) {
          const value = writtenValueOf(write);
          if (value === undefined) {
            written.delete(Grid.cellKey(write.cell));
          } else {
            written.set(Grid.cellKey(write.cell), { cell: write.cell, value });
          }
        }
        break;
      case "layer":
      case "cut":
        written = movedCells(written, event.layer);
        break;
      case "findReplace":
      case "unmeasured":
        written.clear();
        break;
      default: {
        const exhaustive: never = event;
        throw new Error(`Unknown grid event: ${JSON.stringify(exhaustive)}`);
      }
    }
  }
  return [...written.values()];
}

function movedCells(
  written: Map<string, WrittenCell>,
  layer: TrackerLayer,
): Map<string, WrittenCell> {
  return new Map(
    [...written.values()].flatMap(({ cell, value }) => {
      const moved = forwardCell(cell, layer);
      if (moved === undefined) return [];
      return [[Grid.cellKey(moved), { cell: moved, value }]];
    }),
  );
}

// Undefined where the layer deletes the cell, pastes over it, or sorts it to a row the plan can't tell.
function forwardCell(
  cell: GridCell,
  layer: TrackerLayer,
): GridCell | undefined {
  const moved = layer.forward(cellRange(cell));
  if (
    moved === undefined ||
    Grid.isSpanEmpty(moved.rows) ||
    Grid.isSpanEmpty(moved.cols)
  ) {
    return undefined;
  }
  const movedCell = {
    sheetGid: moved.sheetGid,
    rowIndex: moved.rows.startIndex,
    colIndex: moved.cols.startIndex,
  };
  const back = layer.back(movedCell);
  if ("kind" in back || Grid.cellKey(back) !== Grid.cellKey(cell)) {
    return undefined;
  }
  return movedCell;
}

function cellRange({ sheetGid, rowIndex, colIndex }: GridCell): BoundedRange {
  return {
    sheetGid,
    rows: { startIndex: rowIndex, endIndex: rowIndex + 1 },
    cols: { startIndex: colIndex, endIndex: colIndex + 1 },
  };
}

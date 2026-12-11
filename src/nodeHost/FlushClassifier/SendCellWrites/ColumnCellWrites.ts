import type { SheetValue } from "../../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import { backThrough } from "../backThrough.ts";
import type {
  BoundedRange,
  CellWrite,
  GridCell,
  SendGridEvent,
  TrackerLayer,
} from "../flushClassifierTypes.ts";
import { Grid } from "../Grid.ts";
import { writtenValueOf } from "./writtenValueOf.ts";

// A column as it stood when a snapshot captured it, and how many events had landed by then.
export interface CapturedColumn {
  sheetGid: number;
  colIndex: number;
  columnIdRowIndex: number;
  landedEventCount: number;
}

interface WrittenCell {
  cell: GridCell;
  value: SheetValue;
}

// Keys a send's writes to one captured column by the row each cell stood on at the capture.
export class ColumnCellWrites {
  private column: CapturedColumn;
  private isCaptured: boolean;
  // Every cell written, where it stands now until the capture, and where it stood at the capture from then on.
  private written: Map<string, WrittenCell>;
  // What moved cells since the capture.
  private layers: TrackerLayer[];
  // Where the column's head cell stands now; undefined once a request deleted it.
  private head: GridCell | undefined;
  // Cells may have moved unseen since the capture, so no later write can be keyed.
  private isLost: boolean;

  constructor(column: CapturedColumn) {
    this.column = column;
    this.isCaptured = false;
    this.written = new Map();
    this.layers = [];
    this.head = headOf(column);
    this.isLost = false;
  }

  get byRowIndex(): Map<number, SheetValue> {
    const { sheetGid, colIndex } = this.column;
    return new Map(
      [...this.written.values()]
        .filter(
          ({ cell }) =>
            cell.sheetGid === sheetGid && cell.colIndex === colIndex,
        )
        .map(({ cell, value }) => [cell.rowIndex, value]),
    );
  }

  replay(events: SendGridEvent[]): this {
    const { landedEventCount } = this.column;
    const beforeCapture = events.slice(0, landedEventCount);
    const headLifts = cutsLifting(headOf(this.column), beforeCapture);
    for (const event of beforeCapture) {
      this._replayEvent({ event, isHeadLift: headLifts.has(event) });
    }
    this.isCaptured = true;
    for (const event of events.slice(landedEventCount)) {
      this._replayEvent({ event, isHeadLift: isCutLifting(this.head, event) });
    }
    return this;
  }

  private _replayEvent({
    event,
    isHeadLift,
  }: {
    event: SendGridEvent;
    isHeadLift: boolean;
  }): void {
    switch (event.kind) {
      case "write":
        this._replayWrites(event.writes);
        return;
      case "layer":
        this._replayLayer(event.layer);
        return;
      case "cut":
        // A cut that lifts the column's head moves the column; any other only changes what its cells hold.
        if (isHeadLift) {
          this._replayLayer(event.layer);
        } else {
          this._replayWrites(event.writes);
        }
        return;
      case "findReplace":
        this.written.clear();
        return;
      case "unmeasured":
        this.written.clear();
        this.isLost = this.isCaptured;
        return;
    }
    throw new Error(`Unknown grid event: ${JSON.stringify(event)}`);
  }
  private _replayWrites(writes: CellWrite[]): void {
    if (this.isLost) return;
    for (const write of writes) {
      const cell = backThrough(this.layers, write.cell);
      if ("kind" in cell) {
        // A sorted row's write may have landed on any row of the column.
        if (cell.kind === "reordered" && this._isUnderHead(write.cell)) {
          this.written.clear();
        }
        continue;
      }
      const value = writtenValueOf(write);
      if (value === undefined) {
        this.written.delete(Grid.cellKey(cell));
      } else {
        this.written.set(Grid.cellKey(cell), { cell, value });
      }
    }
  }
  private _isUnderHead({ sheetGid, colIndex }: GridCell): boolean {
    return this.head?.sheetGid === sheetGid && this.head.colIndex === colIndex;
  }
  private _replayLayer(layer: TrackerLayer): void {
    if (!this.isCaptured) {
      this.written = movedCells(this.written, layer);
      return;
    }
    this.layers.push(layer);
    if (this.head !== undefined) this.head = forwardCell(this.head, layer);
  }
}

function headOf({
  sheetGid,
  colIndex,
  columnIdRowIndex,
}: CapturedColumn): GridCell {
  return { sheetGid, rowIndex: columnIdRowIndex, colIndex };
}

// Which of these events cut a cell that stands at head after them all, by tracing it back through them.
function cutsLifting(
  head: GridCell,
  events: SendGridEvent[],
): Set<SendGridEvent> {
  const lifts = new Set<SendGridEvent>();
  let current = head;
  for (const event of events.toReversed()) {
    if (event.kind !== "layer" && event.kind !== "cut") continue;
    const earlier = event.layer.back(current);
    if ("kind" in earlier) {
      // A sort keeps a head cell in place; any other event created it.
      if (earlier.kind === "reordered") continue;
      return lifts;
    }
    if (isCutLifting(earlier, event)) lifts.add(event);
    current = earlier;
  }
  return lifts;
}

function isCutLifting(
  head: GridCell | undefined,
  event: SendGridEvent,
): boolean {
  return (
    event.kind === "cut" &&
    head !== undefined &&
    Grid.isInBounded(event.source, head)
  );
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

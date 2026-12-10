import type { SheetValue } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type { SendGridEvent } from "./flushClassifierTypes.ts";
import {
  type CapturedColumn,
  ColumnCellWrites,
} from "./SendCellWrites/ColumnCellWrites.ts";

// What a whole send writes and moves, across the new reads that each start a fresh FlushTracker; only landed flushes count.
export class SendCellWrites {
  private landed: SendGridEvent[];
  private flush: SendGridEvent[];

  constructor() {
    this.landed = [];
    this.flush = [];
  }

  // How many events the landed flushes made: where in the send a column was captured.
  get landedEventCount(): number {
    return this.landed.length;
  }

  record(event: SendGridEvent): this {
    this.flush.push(event);
    return this;
  }
  // Drops what a flush that never landed recorded.
  startFlush(): this {
    this.flush = [];
    return this;
  }
  landFlush(): this {
    this.landed = [...this.landed, ...this.flush];
    this.flush = [];
    return this;
  }
  // The last value the send wrote to each cell of a column, by the row it stood on when captured.
  writtenIn(column: CapturedColumn): Map<number, SheetValue> {
    return new ColumnCellWrites(column).replay(this.landed).byRowIndex;
  }
}

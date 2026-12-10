import type { SheetValue } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import { quotedTabTitle } from "../../00_Source/RawSource/quotedTabTitle.ts";
import { colLetters } from "../colLetters.ts";
import { columnIdCell, type KeyableColumn } from "../flushSnapshotPlan.ts";
import type { ReadsBeforeFlush } from "../ReadsBeforeFlush.ts";

// A run of a column's cells the reads don't cover; no end runs to the tab's.
export interface CellGap {
  a1Range: string;
  startRowIndex: number;
}

export interface ColumnBeforeFlushProps {
  // The held column, which names the tab and column-ID row.
  column: KeyableColumn;
  // The column to take on that tab: the held column's own, or its Table's ID column.
  colIndex: number;
  reads: ReadsBeforeFlush;
}

interface GapRows {
  startRowIndex: number;
  endRowIndex: number | undefined;
}

// One column's cells just before the flush, from the tab's first row: what the reads cover, and the runs of cells to read fresh.
export class ColumnBeforeFlush {
  static init(props: ColumnBeforeFlushProps): ColumnBeforeFlush {
    return new ColumnBeforeFlush(props);
  }

  private tabTitle: string;
  private colIndex: number;
  private cells: (SheetValue | undefined)[];
  readonly gaps: CellGap[];

  constructor({ column, colIndex, reads }: ColumnBeforeFlushProps) {
    this.tabTitle = column.tabTitle;
    this.colIndex = colIndex;
    const cells = reads.cellsDown(columnIdCell(column, colIndex));
    this.cells = [...(cells ?? [])];
    this.gaps = this._gapsFrom(column.columnIdRowIndex, cells);
  }

  // Blank where neither the reads nor a fresh read gave a value; Google trims trailing blanks.
  get values(): SheetValue[] {
    return Array.from(this.cells, (value) => value ?? "");
  }

  fill({ startRowIndex }: CellGap, values: SheetValue[]): this {
    for (const [offset, value] of values.entries()) {
      this.cells[startRowIndex + offset] = value;
    }
    return this;
  }

  // Each run of uncovered cells from the column-ID row down; the whole column down where the reads gave no tab size.
  private _gapsFrom(
    columnIdRowIndex: number,
    cells: (SheetValue | undefined)[] | undefined,
  ): CellGap[] {
    if (cells === undefined) {
      return [
        this._gap({ startRowIndex: columnIdRowIndex, endRowIndex: undefined }),
      ];
    }
    const gaps: CellGap[] = [];
    let gapStartIndex: number | undefined;
    for (
      let rowIndex = columnIdRowIndex;
      rowIndex <= cells.length;
      rowIndex++
    ) {
      const isUncovered =
        rowIndex < cells.length && cells[rowIndex] === undefined;
      if (isUncovered && gapStartIndex === undefined) gapStartIndex = rowIndex;
      if (!isUncovered && gapStartIndex !== undefined) {
        gaps.push(
          this._gap({ startRowIndex: gapStartIndex, endRowIndex: rowIndex }),
        );
        gapStartIndex = undefined;
      }
    }
    return gaps;
  }
  private _gap({ startRowIndex, endRowIndex }: GapRows): CellGap {
    const letters = colLetters(this.colIndex);
    const end = `${letters}${endRowIndex ?? ""}`;
    return {
      a1Range: `${quotedTabTitle(this.tabTitle)}!${letters}${startRowIndex + 1}:${end}`,
      startRowIndex,
    };
  }
}

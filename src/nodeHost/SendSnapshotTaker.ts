import type { GoogleRequest } from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import {
  HttpSpreadsheet,
  type HttpSpreadsheetProps,
  type SheetValue,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import { tableLayout } from "../01_SpreadsheetSchema/tableLayout.ts";
import { colLetters } from "./colLetters.ts";
import type {
  GridCell,
  HeldColumn,
  HeldItem,
} from "./FlushClassifier/flushClassifierTypes.ts";
import type { SendCellWrites } from "./FlushClassifier/SendCellWrites.ts";
import {
  columnKey,
  type FlushSnapshotPlan,
  type KeyableColumn,
  type PlannedColumn,
} from "./flushSnapshotPlan.ts";
import type { ReadsBeforeFlush } from "./ReadsBeforeFlush.ts";
import { rowIdsAfterFill } from "./SendSnapshotTaker/rowIdsAfterFill.ts";

// A body cell whose row's ID cell was blank before the flush that changed the column, which gave it no ID `rowIdsAfterFill` could key it by; named by its sheet row, base 1.
export interface UnkeyedSnapshotCell {
  sheetRow: number;
  value: SheetValue;
}

// A held column as it stood before the send, head rows included, so a deleted column can be recreated where it was.
export interface SnapshotColumn extends Pick<
  HeldColumn,
  | "sheetGid"
  | "tabTitle"
  | "table"
  | "tableId"
  | "header"
  | "colIndex"
  | "columnIdRowIndex"
> {
  columnId: string;
  // The column ID its Table's ID column held before the send, which finds that column after a header rename; undefined where it was blank.
  idColumnId?: string | undefined;
  // From the column ID row to the header row, by position: head rows have no row ID.
  headValues: SheetValue[];
  // Each body cell by the ID its row held before the send, or had filled by the flush that changed the column; a blank included, so restore clears a cell the send filled.
  cellsByRowId: Record<string, SheetValue>;
  // The last value the send wrote to each of those cells, taken from the plan; a cell it wrote none to, or one the plan can't tell, is left out.
  writtenByRowId: Record<string, SheetValue>;
  // Only the non-blank ones, which restore names as homeless.
  cellsWithoutRowId: UnkeyedSnapshotCell[];
}

// What a send changes, as it stood just before the send, and the held items only version history undoes.
export interface SendSnapshot {
  columns: SnapshotColumn[];
  versionHistoryItems: HeldItem[];
}

// A planned column and its Table's ID column as they stood before the flush, from the tab's first row; Google trims trailing blanks.
interface ColumnAtFlush extends PlannedColumn {
  values: SheetValue[];
  idsBefore: SheetValue[];
  flushRequests: GoogleRequest[];
  landedEventCount: number;
}

// A column's cells from the reads, by row index; undefined for a cell they don't cover.
type ColumnFromReads = (SheetValue | undefined)[];

// A run of a column's cells the reads don't cover; no end runs to the tab's.
interface CellGap {
  key: string;
  a1Range: string;
  startRowIndex: number;
}

interface ColumnTop {
  tabTitle: string;
  sheetGid: number;
  colIndex: number;
  columnIdRowIndex: number;
}

type RowIdsForProps = Pick<
  ColumnAtFlush,
  "column" | "idsBefore" | "flushRequests"
>;

// A saved column before the send ends, so before its written values are known.
type KeyedSnapshotColumn = Omit<SnapshotColumn, "writtenByRowId">;

// A saved column and where its cells stood when saved, for the send's writes to be joined to it.
interface CapturedSnapshotColumn {
  column: KeyedSnapshotColumn;
  rowIds: SheetValue[];
  landedEventCount: number;
}

interface KeyedColumnProps {
  column: KeyableColumn;
  columnId: string;
  values: SheetValue[];
  rowIds: SheetValue[];
}

export type SendSnapshotTakerProps = HttpSpreadsheetProps;

// One snapshot per send: each column is saved, with its Table's ID column, as it stood before the first flush that changes it, from the gate's reads where they cover it.
export class SendSnapshotTaker {
  private spreadsheet: HttpSpreadsheet;
  private captured: CapturedSnapshotColumn[];
  private capturedColumnKeys: Set<string>;
  private versionHistoryItems: HeldItem[];
  private hasStarted: boolean;
  constructor(props: SendSnapshotTakerProps) {
    this.spreadsheet = HttpSpreadsheet.init(props);
    this.captured = [];
    this.capturedColumnKeys = new Set();
    this.versionHistoryItems = [];
    this.hasStarted = false;
  }
  static init(props: SendSnapshotTakerProps): SendSnapshotTaker {
    return new SendSnapshotTaker(props);
  }
  // Called just before a covered flush goes out; a plan holding nothing takes no read, and one its reads cover takes none.
  capture(
    {
      columns,
      reads,
      versionHistoryItems,
      landedEventCount,
    }: FlushSnapshotPlan,
    flushRequests: GoogleRequest[],
  ): this {
    if (columns.length === 0 && versionHistoryItems.length === 0) return this;
    this.hasStarted = true;
    this.versionHistoryItems.push(...versionHistoryItems);
    const freshColumns = columns.filter(
      ({ column }) => !this._isCaptured(column, reads.columnIdAt(column)),
    );
    const valuesByColumn = this._valuesWithIdColumns(
      freshColumns.map(({ column }) => column),
      reads,
    );
    for (const planned of freshColumns) {
      const { column } = planned;
      this._keepColumn({
        ...planned,
        values: valuesByColumn.get(columnKey(column)) ?? [],
        idsBefore: valuesByColumn.get(idColumnKey(column)) ?? [],
        flushRequests,
        landedEventCount,
      });
    }
    return this;
  }
  // Undefined when the send held nothing.
  finished(cellWrites: SendCellWrites): SendSnapshot | undefined {
    if (!this.hasStarted) return undefined;
    return {
      columns: this.captured.map((captured) => ({
        ...captured.column,
        writtenByRowId: writtenByRowId(captured, cellWrites),
      })),
      versionHistoryItems: this.versionHistoryItems,
    };
  }
  // A column is known by its Table and column ID, since an earlier flush may have moved it.
  private _isCaptured(
    { tableId }: KeyableColumn,
    columnId: string | undefined,
  ): boolean {
    return (
      columnId !== undefined &&
      this.capturedColumnKeys.has(capturedKey(tableId, columnId))
    );
  }
  // The columns and their Tables' ID columns, each column once, by column key: from the reads, with one read of the cells they don't cover.
  private _valuesWithIdColumns(
    columns: KeyableColumn[],
    reads: ReadsBeforeFlush,
  ): Map<string, SheetValue[]> {
    const tops = new Map(
      columns.flatMap((column) => [
        [columnKey(column), columnTop(column, column.colIndex)],
        [idColumnKey(column), columnTop(column, column.idColIndex)],
      ]),
    );
    const cellsByColumn = new Map<string, ColumnFromReads>();
    const gaps: CellGap[] = [];
    for (const [key, top] of tops) {
      const cells = reads.cellsDown(columnTopCell(top));
      cellsByColumn.set(key, [...(cells ?? [])]);
      gaps.push(...cellGaps(key, top, cells));
    }
    const freshValues =
      gaps.length === 0
        ? []
        : this.spreadsheet.columnValues(gaps.map(({ a1Range }) => a1Range));
    for (const [index, { key, startRowIndex }] of gaps.entries()) {
      const cells = cellsByColumn.get(key) ?? [];
      for (const [offset, value] of (freshValues[index] ?? []).entries()) {
        cells[startRowIndex + offset] = value;
      }
    }
    return new Map(
      [...cellsByColumn].map(([key, cells]) => [
        key,
        Array.from(cells, (value) => value ?? ""),
      ]),
    );
  }
  private _keepColumn({
    column,
    items,
    values,
    idsBefore,
    flushRequests,
    landedEventCount,
  }: ColumnAtFlush): void {
    const columnId = columnIdOf(values[column.columnIdRowIndex]);
    // RunReads.heldColumn drops a column whose ID read blank, so this guards an ID cleared after the dry run, or one the run never read.
    if (columnId === undefined) {
      this.versionHistoryItems.push(...items);
      return;
    }
    if (this._isCaptured(column, columnId)) return;
    this.capturedColumnKeys.add(capturedKey(column.tableId, columnId));
    const rowIds = rowIdsFor({ column, idsBefore, flushRequests });
    this.captured.push({
      column: keyedColumn({ column, columnId, values, rowIds }),
      rowIds,
      landedEventCount,
    });
  }
}

function idColumnKey({ sheetGid, idColIndex }: KeyableColumn): string {
  return columnKey({ sheetGid, colIndex: idColIndex });
}

function capturedKey(tableId: string, columnId: string): string {
  return `${tableId}:${columnId}`;
}

function columnTop(column: KeyableColumn, colIndex: number): ColumnTop {
  const { tabTitle, sheetGid, columnIdRowIndex } = column;
  return { tabTitle, sheetGid, colIndex, columnIdRowIndex };
}

function columnTopCell({
  sheetGid,
  colIndex,
  columnIdRowIndex,
}: ColumnTop): GridCell {
  return { sheetGid, colIndex, rowIndex: columnIdRowIndex };
}

// Each run of uncovered cells from the column-ID row down; the whole column down where the reads gave no tab size.
function cellGaps(
  key: string,
  top: ColumnTop,
  cells: ColumnFromReads | undefined,
): CellGap[] {
  const { columnIdRowIndex } = top;
  if (cells === undefined) {
    return [cellGap(key, top, columnIdRowIndex, undefined)];
  }
  const gaps: CellGap[] = [];
  let gapStartIndex: number | undefined;
  for (let rowIndex = columnIdRowIndex; rowIndex <= cells.length; rowIndex++) {
    const isUncovered =
      rowIndex < cells.length && cells[rowIndex] === undefined;
    if (isUncovered && gapStartIndex === undefined) gapStartIndex = rowIndex;
    if (!isUncovered && gapStartIndex !== undefined) {
      gaps.push(cellGap(key, top, gapStartIndex, rowIndex));
      gapStartIndex = undefined;
    }
  }
  return gaps;
}

function cellGap(
  key: string,
  { tabTitle, colIndex }: ColumnTop,
  startRowIndex: number,
  endRowIndex: number | undefined,
): CellGap {
  const letters = colLetters(colIndex);
  const end = `${letters}${endRowIndex ?? ""}`;
  return {
    key,
    a1Range: `'${tabTitle.replaceAll("'", "''")}'!${letters}${startRowIndex + 1}:${end}`,
    startRowIndex,
  };
}

function columnIdOf(value: SheetValue | undefined): string | undefined {
  return typeof value === "string" && value !== "" ? value : undefined;
}

// The ID column itself takes no filled ID, so restore never blanks one the send minted.
function rowIdsFor({
  column,
  idsBefore,
  flushRequests,
}: RowIdsForProps): SheetValue[] {
  const { sheetGid, colIndex, idColIndex, columnIdRowIndex } = column;
  if (colIndex === idColIndex) return idsBefore;
  return rowIdsAfterFill({
    idsBefore,
    sheetGid,
    idColIndex,
    topDataRowIndex: topDataRowIndexOf(columnIdRowIndex),
    requests: flushRequests,
  });
}

// The column's head rows by position and each body row's cell by its row ID.
function keyedColumn({
  column,
  columnId,
  values,
  rowIds,
}: KeyedColumnProps): KeyedSnapshotColumn {
  const { sheetGid, tabTitle, table, tableId, header, colIndex } = column;
  const { columnIdRowIndex } = column;
  const topDataRowIndex = topDataRowIndexOf(columnIdRowIndex);
  const cellsByRowId = Object.fromEntries(
    [...rowIndexById(rowIds, columnIdRowIndex)].map(([rowId, rowIndex]) => [
      rowId,
      values[rowIndex] ?? "",
    ]),
  );
  const cellsWithoutRowId: UnkeyedSnapshotCell[] = [];
  for (const [rowIndex, value] of values.entries()) {
    if (rowIndex < topDataRowIndex || value === "") continue;
    if ((rowIds[rowIndex] ?? "") === "") {
      cellsWithoutRowId.push({ sheetRow: rowIndex + 1, value });
    }
  }
  return {
    sheetGid,
    tabTitle,
    table,
    tableId,
    header,
    colIndex,
    columnIdRowIndex,
    columnId,
    idColumnId: columnIdOf(rowIds[columnIdRowIndex]),
    headValues: Array.from(
      { length: tableLayout.headerZoneDepth },
      (_, index) => values[columnIdRowIndex + index] ?? "",
    ),
    cellsByRowId,
    cellsWithoutRowId,
  };
}

function writtenByRowId(
  { column, rowIds, landedEventCount }: CapturedSnapshotColumn,
  cellWrites: SendCellWrites,
): Record<string, SheetValue> {
  const { sheetGid, colIndex, columnIdRowIndex } = column;
  const writtenByRow = cellWrites.writtenIn({
    sheetGid,
    colIndex,
    columnIdRowIndex,
    landedEventCount,
  });
  return Object.fromEntries(
    [...rowIndexById(rowIds, columnIdRowIndex)].flatMap(([rowId, rowIndex]) => {
      const value = writtenByRow.get(rowIndex);
      return value === undefined ? [] : [[rowId, value]];
    }),
  );
}

// A row ID two rows shared is its last row's.
function rowIndexById(
  rowIds: SheetValue[],
  columnIdRowIndex: number,
): Map<string, number> {
  const topDataRowIndex = topDataRowIndexOf(columnIdRowIndex);
  return new Map(
    rowIds.flatMap((rowId, rowIndex) =>
      rowIndex >= topDataRowIndex && rowId !== ""
        ? [[String(rowId), rowIndex]]
        : [],
    ),
  );
}

// Save and restore both start a column's body cells here.
export function topDataRowIndexOf(columnIdRowIndex: number): number {
  return columnIdRowIndex + tableLayout.headerZoneDepth;
}

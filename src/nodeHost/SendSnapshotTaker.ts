import {
  HttpSpreadsheet,
  type HttpSpreadsheetProps,
  type SheetValue,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import { colLetters } from "./colLetters.ts";
import type {
  GridCell,
  HeldColumn,
  HeldItem,
} from "./FlushClassifier/flushClassifierTypes.ts";
import type { RunReads } from "./FlushClassifier/RunReads.ts";
import type {
  CellLookup,
  FlushSnapshotPlan,
  PlannedCell,
  PlannedWrite,
  SnapshotAfter,
} from "./flushSnapshotPlan.ts";

// One held cell by its row ID: what it held before the send's first flush that changed it, and what the send's last write to it left.
export interface SnapshotCell {
  rowId: string;
  before: SheetValue;
  after: SnapshotAfter;
}

// A held column by its column ID, with where it stood and its head rows, so a deleted column can be recreated.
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
  // The column ID of the Table's ID column, which restore finds each row by.
  idColumnId: string;
  // Column-ID row first.
  headValues: SheetValue[];
  cells: SnapshotCell[];
}

// What a send changed, keyed by row ID and column ID, and the held items only version history undoes.
export interface SendSnapshot {
  columns: SnapshotColumn[];
  versionHistoryItems: HeldItem[];
}

export type SendSnapshotTakerProps = HttpSpreadsheetProps;

// A lookup's value, from the run's reads or the flush's own batchGet.
type LookupValue = (lookup: CellLookup) => SheetValue;

// One snapshot per send, grown flush by flush from the gate's reads; it reads only the cells those reads don't cover.
export class SendSnapshotTaker {
  private spreadsheet: HttpSpreadsheet;
  private columns: SnapshotColumn[];
  private versionHistoryItems: HeldItem[];
  private hasStarted: boolean;
  // Each kept cell by the read cell it stands on, for the reads the latest flush was judged against.
  private cellsByOrigin: Map<string, SnapshotCell>;
  private originReads: RunReads | undefined;
  constructor(props: SendSnapshotTakerProps) {
    this.spreadsheet = HttpSpreadsheet.init(props);
    this.columns = [];
    this.versionHistoryItems = [];
    this.hasStarted = false;
    this.cellsByOrigin = new Map();
    this.originReads = undefined;
  }
  static init(props: SendSnapshotTakerProps): SendSnapshotTaker {
    return new SendSnapshotTaker(props);
  }
  // Undefined until a flush is captured.
  get snapshot(): SendSnapshot | undefined {
    if (!this.hasStarted) return undefined;
    return {
      columns: this.columns,
      versionHistoryItems: this.versionHistoryItems,
    };
  }
  // Called just before each flush of a send goes out; a batchGet only for the cells no read covered.
  capture({
    cells,
    versionHistoryItems,
    writes,
    reads,
  }: FlushSnapshotPlan): this {
    this.hasStarted = true;
    this.versionHistoryItems.push(...versionHistoryItems);
    if (reads !== this.originReads) {
      this.cellsByOrigin.clear();
      this.originReads = reads;
    }
    const value = this._lookupValue(cells);
    for (const planned of cells) this._keep(planned, value);
    this._keepLastWrites(writes);
    return this;
  }
  // One batchGet of every cell the plan's lookups left unread.
  private _lookupValue(cells: PlannedCell[]): LookupValue {
    const unread = [
      ...new Map(
        cells
          .flatMap(lookupsOf)
          .flatMap((lookup) => (lookup.kind === "unread" ? [lookup] : []))
          .map((lookup) => [cellKey(lookup.cell), lookup]),
      ).values(),
    ];
    const titles = new Map(
      cells.map(({ column }) => [column.sheetGid, column.tabTitle]),
    );
    const values = this._cellValues(
      unread.map(({ cell }) =>
        cellRange(titles.get(cell.sheetGid) ?? "", cell),
      ),
    );
    const read = new Map(
      unread.map((lookup, index) => [
        cellKey(lookup.cell),
        values[index] ?? "",
      ]),
    );
    return (lookup) => {
      if (lookup.kind === "known") return lookup.value;
      return read.get(cellKey(lookup.cell)) ?? "";
    };
  }
  // A cell whose row ID, column ID or ID column's ID is blank can't be keyed, so only version history undoes it.
  private _keep(planned: PlannedCell, value: LookupValue): void {
    const rowId = String(value(planned.rowId));
    const columnId = String(value(planned.columnId));
    const idColumnId = String(value(planned.idColumnId));
    if (rowId === "" || columnId === "" || idColumnId === "") {
      this.versionHistoryItems.push(planned.item);
      return;
    }
    const column = this._columnOf(planned, { columnId, idColumnId, value });
    const kept = column.cells.find((cell) => cell.rowId === rowId);
    // The first flush to change a cell saw what it held before the send.
    if (kept !== undefined) {
      kept.after = planned.after;
      this.cellsByOrigin.set(cellKey(planned.origin), kept);
      return;
    }
    const cell: SnapshotCell = {
      rowId,
      before: value(planned.before),
      after: planned.after,
    };
    column.cells.push(cell);
    this.cellsByOrigin.set(cellKey(planned.origin), cell);
  }
  // A held cell the send writes again, in this flush or a later one, ends holding the last write's value.
  private _keepLastWrites(writes: PlannedWrite[]): void {
    for (const { origin, after } of writes) {
      const kept = this.cellsByOrigin.get(cellKey(origin));
      if (kept !== undefined) kept.after = after;
    }
  }
  private _columnOf(
    planned: PlannedCell,
    { columnId, idColumnId, value }: ColumnKeys,
  ): SnapshotColumn {
    const { tableId } = planned.column;
    const kept = this.columns.find(
      (column) => column.tableId === tableId && column.columnId === columnId,
    );
    if (kept !== undefined) return kept;
    const { sheetGid, tabTitle, table, header, colIndex, columnIdRowIndex } =
      planned.column;
    const column: SnapshotColumn = {
      sheetGid,
      tabTitle,
      table,
      tableId,
      header,
      colIndex,
      columnIdRowIndex,
      columnId,
      idColumnId,
      headValues: planned.headValues.map(value),
      cells: [],
    };
    this.columns.push(column);
    return column;
  }
  private _cellValues(ranges: string[]): SheetValue[] {
    if (ranges.length === 0) return [];
    return this.spreadsheet
      .columnValues(ranges)
      .map((column) => column[0] ?? "");
  }
}

interface ColumnKeys {
  columnId: string;
  idColumnId: string;
  value: LookupValue;
}

function lookupsOf({
  before,
  rowId,
  columnId,
  idColumnId,
  headValues,
}: PlannedCell): CellLookup[] {
  return [before, rowId, columnId, idColumnId, ...headValues];
}

function cellKey({ sheetGid, rowIndex, colIndex }: GridCell): string {
  return `${sheetGid}:${rowIndex}:${colIndex}`;
}

function cellRange(tabTitle: string, { rowIndex, colIndex }: GridCell): string {
  const a1 = `${colLetters(colIndex)}${rowIndex + 1}`;
  return `'${tabTitle.replaceAll("'", "''")}'!${a1}:${a1}`;
}

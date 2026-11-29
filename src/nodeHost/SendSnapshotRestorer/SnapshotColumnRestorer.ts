import type {
  SheetValue,
  TabGrid,
  TabTable,
} from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type { GoogleCellData } from "../FlushClassifier/flushClassifierTypes.ts";
import type { SnapshotCell, SnapshotColumn } from "../SendSnapshotTaker.ts";

type GoogleRequest = GoogleAppsScript.Sheets.Schema.Request;

export type ColumnLabel = Pick<SnapshotColumn, "tabTitle" | "header">;

// A saved value whose row ID no row holds now.
export interface HomelessRow extends ColumnLabel {
  row: string;
}

// A saved cell's row ID that two or more rows hold now, so restore can't tell which row its value belongs on.
export interface DuplicateRowId extends Pick<
  SnapshotColumn,
  "tabTitle" | "table"
> {
  rowId: string;
  // 1-based, as the sheet shows them.
  sheetRows: number[];
}

// A tab as it stands now, each column from its first row.
export interface CurrentTab {
  grid: TabGrid;
  columns: SheetValue[][];
}

export interface SnapshotColumnRestorerProps {
  column: SnapshotColumn;
  colIndex: number;
  // Each row ID in the Table's body now, with every row index holding it.
  rowIndexesById: Map<string, number[]>;
}

export interface ColumnRestoreResult {
  rowCount: number;
  homelessRows: HomelessRow[];
  requests: GoogleRequest[];
}

interface RowTarget {
  rowIndex: number;
  value: SheetValue;
}

// One saved column put back where it stands now: each saved cell onto the row holding its row ID.
export class SnapshotColumnRestorer {
  private column: SnapshotColumn;
  private colIndex: number;
  private rowIndexesById: Map<string, number[]>;
  constructor(props: SnapshotColumnRestorerProps) {
    this.column = props.column;
    this.colIndex = props.colIndex;
    this.rowIndexesById = props.rowIndexesById;
  }
  static init(props: SnapshotColumnRestorerProps): SnapshotColumnRestorer {
    return new SnapshotColumnRestorer(props);
  }
  get duplicateRowIds(): DuplicateRowId[] {
    const { tabTitle, table } = this.column;
    return this.column.cells.flatMap(({ rowId }) => {
      const rowIndexes = this.rowIndexesById.get(rowId) ?? [];
      if (rowIndexes.length < 2) return [];
      const sheetRows = rowIndexes.map((rowIndex) => rowIndex + 1);
      return [{ tabTitle, table, rowId, sheetRows }];
    });
  }
  restore(): ColumnRestoreResult {
    const targets: RowTarget[] = [];
    const homelessRows: HomelessRow[] = [];
    const { tabTitle, header } = this.column;
    for (const cell of this.column.cells) {
      const rowIndex = this._landing(cell);
      if (rowIndex !== undefined) {
        targets.push({ rowIndex, value: cell.before });
      } else if (cell.before !== "") {
        homelessRows.push({ tabTitle, header, row: `row ID ${cell.rowId}` });
      }
    }
    return {
      rowCount: targets.length,
      homelessRows,
      requests: this._cellWrites(targets),
    };
  }
  private _landing({ rowId }: SnapshotCell): number | undefined {
    const rowIndexes = this.rowIndexesById.get(rowId) ?? [];
    return rowIndexes.length === 1 ? rowIndexes[0] : undefined;
  }
  // One updateCells per run of consecutive rows, so a row no saved value lands on is left alone.
  private _cellWrites(targets: RowTarget[]): GoogleRequest[] {
    const sorted = targets.toSorted((a, b) => a.rowIndex - b.rowIndex);
    const runs = sorted.reduce((byRun, target) => {
      const run = byRun.at(-1);
      const last = run?.at(-1);
      if (
        run !== undefined &&
        last !== undefined &&
        last.rowIndex + 1 === target.rowIndex
      ) {
        run.push(target);
      } else {
        byRun.push([target]);
      }
      return byRun;
    }, [] as RowTarget[][]);
    return runs.map((run) => ({
      updateCells: {
        range: {
          sheetId: this.column.sheetGid,
          startRowIndex: run[0]?.rowIndex ?? 0,
          endRowIndex: (run.at(-1)?.rowIndex ?? 0) + 1,
          startColumnIndex: this.colIndex,
          endColumnIndex: this.colIndex + 1,
        },
        rows: run.map(({ value }) => ({ values: [enteredCell(value)] })),
        fields: "userEnteredValue",
      },
    }));
  }
}

// The Table the column stood in, by the ID the snapshot recorded; undefined where it is gone.
export function tableOf(
  tab: CurrentTab,
  { tableId }: SnapshotColumn,
): TabTable | undefined {
  return tab.grid.tables.find((table) => table.tableId === tableId);
}

// A value as values:batchGet gave it under FORMULA, entered again; a blank clears the cell.
export function enteredCell(value: SheetValue): GoogleCellData {
  if (value === "") return {};
  if (typeof value === "number") {
    return { userEnteredValue: { numberValue: value } };
  }
  if (typeof value === "boolean") {
    return { userEnteredValue: { boolValue: value } };
  }
  if (value.startsWith("=")) {
    return { userEnteredValue: { formulaValue: value } };
  }
  return { userEnteredValue: { stringValue: value } };
}

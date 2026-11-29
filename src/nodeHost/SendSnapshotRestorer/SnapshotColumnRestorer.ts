import type {
  SheetValue,
  TabGrid,
  TabTable,
} from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type { GoogleCellData } from "../FlushClassifier/flushClassifierTypes.ts";
import type { SnapshotAfter } from "../flushSnapshotPlan.ts";
import type { SnapshotCell, SnapshotColumn } from "../SendSnapshotTaker.ts";

type GoogleRequest = GoogleAppsScript.Sheets.Schema.Request;

export type ColumnLabel = Pick<SnapshotColumn, "tabTitle" | "header">;

// A saved value whose row ID no row holds now.
export interface HomelessRow extends ColumnLabel {
  row: string;
}

// A saved cell's row ID that two or more rows hold now, so restore can't tell which row its value belongs on.
export interface DuplicatedSavedRowId extends Pick<
  SnapshotColumn,
  "tabTitle" | "table"
> {
  rowId: string;
  // 1-based, as the sheet shows them.
  sheetRows: number[];
}

// A saved cell that holds neither what the send left there nor what it held before, so writing it back would lose a later change.
export interface ChangedCell extends ColumnLabel {
  rowId: string;
  // 1-based, as the sheet shows it.
  sheetRow: number;
  sent: SnapshotAfter;
  now: SheetValue;
}

// A tab as it stands now, each column from its first row.
export interface CurrentTab {
  grid: TabGrid;
  columns: SheetValue[][];
}

export interface SnapshotColumnRestorerProps {
  column: SnapshotColumn;
  colIndex: number;
  // The column's values now, from the tab's first row.
  values: SheetValue[];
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

// One saved column put back where it stands now: each saved cell onto the row holding its row ID, unless it changed since the send.
export class SnapshotColumnRestorer {
  private column: SnapshotColumn;
  private colIndex: number;
  private values: SheetValue[];
  private rowIndexesById: Map<string, number[]>;
  constructor(props: SnapshotColumnRestorerProps) {
    this.column = props.column;
    this.colIndex = props.colIndex;
    this.values = props.values;
    this.rowIndexesById = props.rowIndexesById;
  }
  static init(props: SnapshotColumnRestorerProps): SnapshotColumnRestorer {
    return new SnapshotColumnRestorer(props);
  }
  get duplicateRowIds(): DuplicatedSavedRowId[] {
    const { tabTitle, table } = this.column;
    return this.column.cells.flatMap(({ rowId }) => {
      const rowIndexes = this.rowIndexesById.get(rowId) ?? [];
      if (rowIndexes.length < 2) return [];
      const sheetRows = rowIndexes.map((rowIndex) => rowIndex + 1);
      return [{ tabTitle, table, rowId, sheetRows }];
    });
  }
  get changedCells(): ChangedCell[] {
    const { tabTitle, header } = this.column;
    return this.column.cells.flatMap((cell) => {
      const rowIndex = this._landing(cell);
      if (rowIndex === undefined) return [];
      const now = this.values[rowIndex] ?? "";
      if (!isChanged(cell, now)) return [];
      const { rowId, after: sent } = cell;
      return [{ tabTitle, header, rowId, sheetRow: rowIndex + 1, sent, now }];
    });
  }
  // A changed cell is left as it is.
  restore(): ColumnRestoreResult {
    const targets: RowTarget[] = [];
    const homelessRows: HomelessRow[] = [];
    const { tabTitle, header } = this.column;
    for (const cell of this.column.cells) {
      const rowIndex = this._landing(cell);
      if (rowIndex !== undefined) {
        if (!isChanged(cell, this.values[rowIndex] ?? "")) {
          targets.push({ rowIndex, value: cell.before });
        }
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

// A cell holding what it held before the send loses nothing to the restore; one whose send left a value no plan shows can't be shown unchanged.
function isChanged({ before, after }: SnapshotCell, now: SheetValue): boolean {
  if (now === before) return false;
  switch (after.kind) {
    case "value":
      return now !== after.value;
    case "deleted":
      return now !== "";
    case "unknown":
      return true;
    default: {
      const exhaustive: never = after;
      throw new Error(`Unknown snapshot after: ${JSON.stringify(exhaustive)}`);
    }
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

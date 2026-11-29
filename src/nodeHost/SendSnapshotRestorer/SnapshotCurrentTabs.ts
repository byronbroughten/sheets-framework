import type {
  HttpSpreadsheet,
  TabGrid,
  TabTable,
} from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import {
  duplicateRowIds,
  type RowWithId,
} from "../../01_SpreadsheetSchema/duplicateRowIds.ts";
import { tableLayout } from "../../01_SpreadsheetSchema/tableLayout.ts";
import { colLetters } from "../colLetters.ts";
import type { SendSnapshot, SnapshotColumn } from "../SendSnapshotTaker.ts";
import { SnapshotColumnRecreator } from "./SnapshotColumnRecreator.ts";
import {
  type CurrentTab,
  SnapshotColumnRestorer,
  tableOf,
} from "./SnapshotColumnRestorer.ts";

type GoogleRequest = GoogleAppsScript.Sheets.Schema.Request;

export interface SnapshotCurrentTabsProps {
  snapshot: SendSnapshot;
  tabs: Map<number, CurrentTab>;
}

export interface SnapshotCurrentTabsReadProps {
  spreadsheet: HttpSpreadsheet;
  snapshot: SendSnapshot;
}

// The tabs as the recreated columns leave them, and the requests that recreate them.
interface TabsRecreation {
  tabs: SnapshotCurrentTabs;
  requests: GoogleRequest[];
  columns: SnapshotColumn[];
}

// The snapshot's tabs as they stand now, by sheet ID. Recreating deleted columns returns a new one, so a later lookup finds each recreated column.
export class SnapshotCurrentTabs {
  private snapshot: SendSnapshot;
  private tabs: Map<number, CurrentTab>;
  constructor(props: SnapshotCurrentTabsProps) {
    this.snapshot = props.snapshot;
    this.tabs = props.tabs;
  }
  static init(props: SnapshotCurrentTabsProps): SnapshotCurrentTabs {
    return new SnapshotCurrentTabs(props);
  }
  // One GET for the tabs' sizes and Tables, then one values:batchGet of each affected tab whole.
  static read({
    spreadsheet,
    snapshot,
  }: SnapshotCurrentTabsReadProps): SnapshotCurrentTabs {
    const sheetGids = new Set(snapshot.columns.map(({ sheetGid }) => sheetGid));
    const grids = spreadsheet
      .tabGrids()
      .filter(
        (grid) =>
          sheetGids.has(grid.sheetGid) &&
          grid.rowCount > 0 &&
          grid.columnCount > 0,
      );
    if (grids.length === 0) {
      return SnapshotCurrentTabs.init({ snapshot, tabs: new Map() });
    }
    const values = spreadsheet.rangeColumns(grids.map(tabRange));
    const tabs = new Map(
      grids.map((grid, index): [number, CurrentTab] => [
        grid.sheetGid,
        { grid, columns: values[index] ?? [] },
      ]),
    );
    return SnapshotCurrentTabs.init({ snapshot, tabs });
  }
  // A deleted column comes back first, so its values are written as an overwritten column's are.
  recreated(): TabsRecreation {
    const recreated = new Map(this.tabs);
    const requests: GoogleRequest[] = [];
    const columns: SnapshotColumn[] = [];
    for (const [sheetGid, tab] of this.tabs) {
      const deleted = this.snapshot.columns.filter(
        (column) =>
          column.sheetGid === sheetGid &&
          colIndexOf(tab, column.columnIdRowIndex, column.columnId) ===
            undefined,
      );
      if (deleted.length === 0) continue;
      const recreation = SnapshotColumnRecreator.init({
        tab,
        columns: deleted,
      }).recreate();
      recreated.set(sheetGid, recreation.tab);
      requests.push(...recreation.requests);
      columns.push(...recreation.columns);
    }
    return {
      tabs: SnapshotCurrentTabs.init({
        snapshot: this.snapshot,
        tabs: recreated,
      }),
      requests,
      columns,
    };
  }
  // Undefined where the column's tab or Table, found by its recorded ID, is gone, so it couldn't be recreated.
  columnRestorer(column: SnapshotColumn): SnapshotColumnRestorer | undefined {
    const tab = this.tabs.get(column.sheetGid);
    if (tab === undefined) return undefined;
    const table = tableOf(tab, column);
    if (table === undefined) return undefined;
    const columnIdRowIndex = columnIdRowOf(table);
    const colIndex = colIndexOf(tab, columnIdRowIndex, column.columnId);
    if (colIndex === undefined) return undefined;
    return SnapshotColumnRestorer.init({
      column,
      colIndex,
      values: tab.columns[colIndex] ?? [],
      rowIndexesById: rowIndexesById(tab, table, column.idColumnId),
    });
  }
}

function tabRange({ title, rowCount, columnCount }: TabGrid): string {
  const lastColumn = colLetters(columnCount - 1);
  return `'${title.replaceAll("'", "''")}'!A1:${lastColumn}${rowCount}`;
}

// Where the Table's column IDs sit now, which rows inserted above it move.
function columnIdRowOf(table: TabTable): number {
  return table.range.startRowIndex - tableLayout.headRowOffsets.columnId;
}

function colIndexOf(
  tab: CurrentTab,
  columnIdRowIndex: number,
  columnId: string,
): number | undefined {
  const colIndex = tab.columns.findIndex(
    (values) => values[columnIdRowIndex] === columnId,
  );
  return colIndex === -1 ? undefined : colIndex;
}

// The Table's body rows by the row ID its ID column, found by its column ID, holds now; empty when that column is gone.
function rowIndexesById(
  tab: CurrentTab,
  table: TabTable,
  idColumnId: string,
): Map<string, number[]> {
  const idColIndex = colIndexOf(tab, columnIdRowOf(table), idColumnId);
  if (idColIndex === undefined) return new Map();
  const rowIds = tab.columns[idColIndex] ?? [];
  const { startRowIndex, endRowIndex } = table.range;
  const bodyRows: RowWithId[] = [];
  for (let rowIndex = startRowIndex + 1; rowIndex < endRowIndex; rowIndex++) {
    bodyRows.push({
      rowId: String(rowIds[rowIndex] ?? ""),
      rowNumber: rowIndex,
    });
  }
  return duplicateRowIds.rowNumbersById(bodyRows);
}

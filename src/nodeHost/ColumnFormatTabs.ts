import type { GoogleRequest } from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type {
  FormatCell,
  HttpSpreadsheet,
  TabFormatCells,
  TabFormatRead,
  TableRange,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type { EnteredNumberFormat } from "../00_Source/RawSource/RawSource.ts";
import type { SnapshotColumnPlace } from "../01_SpreadsheetSchema/snapshotTraits.ts";
import { tableLayout } from "../01_SpreadsheetSchema/tableLayout.ts";
import { topDataRowIndexOf } from "../01_SpreadsheetSchema/topDataRowIndexOf.ts";
import { rowIdsAfterFill } from "./SendSnapshotTaker/rowIdsAfterFill.ts";

export interface ColumnFormatTabsProps {
  tabs: TabFormatCells[];
}

export interface ColumnFormatTabsFetchProps {
  spreadsheet: HttpSpreadsheet;
  places: SnapshotColumnPlace[];
}

export interface ColumnFormatRowsProps {
  place: SnapshotColumnPlace;
  // The flush about to go out, whose filled row IDs key rows read before it; none where no flush follows the read.
  flushRequests?: GoogleRequest[];
}

// A body row's entered number format, null where it has none.
export interface ColumnFormatRow {
  rowId: string;
  rowIndex: number;
  numberFormat: EnteredNumberFormat | null;
}

// The tabs of some columns, read for those columns' number formats.
export class ColumnFormatTabs {
  static init(props: ColumnFormatTabsProps): ColumnFormatTabs {
    return new ColumnFormatTabs(props);
  }

  private tabsByGid: Map<number, TabFormatCells>;

  constructor({ tabs }: ColumnFormatTabsProps) {
    this.tabsByGid = new Map(tabs.map((tab) => [tab.sheetGid, tab]));
  }

  // One read, and none for no column.
  static fetch({
    spreadsheet,
    places,
  }: ColumnFormatTabsFetchProps): ColumnFormatTabs {
    const tabs =
      places.length === 0
        ? []
        : spreadsheet.tabFormatCells(tabFormatReads(places));
    return ColumnFormatTabs.init({ tabs });
  }
  // The column's body rows that have a row ID; undefined where its tab wasn't read, or its Table, the column or the Table's ID column is missing.
  rows({
    place,
    flushRequests = [],
  }: ColumnFormatRowsProps): ColumnFormatRow[] | undefined {
    const { sheetGid, tableId, columnId, columnIdRowIndex } = place;
    const tab = this.tabsByGid.get(sheetGid);
    const range = tab?.tables.find((table) => table.tableId === tableId)?.range;
    if (tab === undefined || range === undefined) return undefined;
    const { endRowIndex } = range;
    const colIndex = colIndexIn(tab.cells[columnIdRowIndex], range, columnId);
    const headerRowIndex =
      columnIdRowIndex + tableLayout.headRowOffsets.columnId;
    const idColIndex = colIndexIn(
      tab.cells[headerRowIndex],
      range,
      tableLayout.idHeader,
    );
    if (colIndex === undefined || idColIndex === undefined) return undefined;
    const topDataRowIndex = topDataRowIndexOf(columnIdRowIndex);
    const rowIds = rowIdsAfterFill({
      idsBefore: Array.from(
        { length: endRowIndex },
        (_, rowIndex) => tab.cells[rowIndex]?.[idColIndex]?.value ?? "",
      ),
      sheetGid,
      idColIndex,
      topDataRowIndex,
      requests: flushRequests,
    });
    return rowIds.flatMap((rowId, rowIndex) => {
      if (rowIndex < topDataRowIndex || rowId === "") return [];
      const numberFormat =
        tab.cells[rowIndex]?.[colIndex]?.numberFormat ?? null;
      return [{ rowId: String(rowId), rowIndex, numberFormat }];
    });
  }
}

// One read per tab, from the highest column ID row of its columns.
function tabFormatReads(places: SnapshotColumnPlace[]): TabFormatRead[] {
  const startRows = places.reduce(
    (byGid, { sheetGid, columnIdRowIndex }) =>
      byGid.set(
        sheetGid,
        Math.min(byGid.get(sheetGid) ?? columnIdRowIndex, columnIdRowIndex),
      ),
    new Map<number, number>(),
  );
  return [...startRows].map(([sheetGid, startRowIndex]) => ({
    sheetGid,
    startRowIndex,
  }));
}

// The Table's column whose cell on that row holds the value.
function colIndexIn(
  row: FormatCell[] | undefined,
  { startColumnIndex, endColumnIndex }: TableRange,
  value: string,
): number | undefined {
  const colIndex = (row ?? []).findIndex(
    (cell, index) =>
      index >= startColumnIndex &&
      index < endColumnIndex &&
      cell?.value === value,
  );
  return colIndex === -1 ? undefined : colIndex;
}

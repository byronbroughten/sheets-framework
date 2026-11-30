import type { GoogleRequest } from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type {
  FormatCell,
  TabFormatCells,
  TabFormatRead,
  TableRange,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type {
  NumberFormatsByRowId,
  SnapshotColumnPlace,
  SnapshotNumberFormat,
} from "../01_SpreadsheetSchema/snapshotTraits.ts";
import { tableLayout } from "../01_SpreadsheetSchema/tableLayout.ts";
import { rowIdsAfterFill } from "./SendSnapshotTaker/rowIdsAfterFill.ts";
import { topDataRowIndexOf } from "./topDataRowIndexOf.ts";

export interface ColumnFormatRowsProps {
  tab: TabFormatCells;
  place: SnapshotColumnPlace;
  // The flush about to go out, whose filled row IDs key rows read before it; none where no flush follows the read.
  flushRequests?: GoogleRequest[];
}

// A body row's entered number format, null where it has none.
export interface ColumnFormatRow {
  rowId: string;
  rowIndex: number;
  numberFormat: SnapshotNumberFormat | null;
}

// One read per tab, from the highest column ID row of its columns.
export function tabFormatReads(places: SnapshotColumnPlace[]): TabFormatRead[] {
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

// The column's body rows that have a row ID; undefined where its Table, the column or the Table's ID column is missing.
export function columnFormatRows({
  tab,
  place,
  flushRequests = [],
}: ColumnFormatRowsProps): ColumnFormatRow[] | undefined {
  const { sheetGid, tableId, columnId, columnIdRowIndex } = place;
  const range = tab.tables.find((table) => table.tableId === tableId)?.range;
  if (range === undefined) return undefined;
  const { endRowIndex } = range;
  const colIndex = colIndexIn(tab.cells[columnIdRowIndex], range, columnId);
  const headerRowIndex = columnIdRowIndex + tableLayout.headRowOffsets.columnId;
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
    const numberFormat = tab.cells[rowIndex]?.[colIndex]?.numberFormat ?? null;
    return [{ rowId: String(rowId), rowIndex, numberFormat }];
  });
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

// A row ID two rows shared is its last row's, as a saved column's is.
export function numberFormatsByRowId(
  rows: ColumnFormatRow[],
): NumberFormatsByRowId {
  return Object.fromEntries(
    rows.map(({ rowId, numberFormat }) => [rowId, numberFormat]),
  );
}

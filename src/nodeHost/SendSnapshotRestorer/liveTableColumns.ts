import type {
  TableRange,
  TabTable,
  TabTableColumn,
} from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type { ColumnTypeBaseline } from "../../01_SpreadsheetSchema/columnBaseline.ts";

// A sheet column's index within its Table, as Google counts a Table's column properties.
export function tableColIndexOf(range: TableRange, colIndex: number): number {
  return colIndex - range.startColumnIndex;
}

// Undefined for a column Google lists no properties for, a recreated one included.
export function liveColumnAt(
  table: TabTable,
  colIndex: number,
): TabTableColumn | undefined {
  const tableColIndex = tableColIndexOf(table.range, colIndex);
  return table.columnProperties.find(
    (column) => column.columnIndex === tableColIndex,
  );
}

// A column Google lists no type or rule for is on Automatic with no rule, as the forward send leaves a null out.
export function liveColumnType(
  table: TabTable,
  colIndex: number,
): ColumnTypeBaseline {
  const column = liveColumnAt(table, colIndex);
  return { type: column?.columnType ?? null, rule: column?.rule ?? null };
}

import { getTableTraitByName } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { SpreadsheetNamed } from "../04_SpreadsheetNamed/SpreadsheetNamed.ts";
import {
  type SheetNameWithIdColumn,
  tableNamesWithIdColumn,
} from "../04_SpreadsheetNamed/TableNameGroups.ts";
import {
  type DuplicateRowIds,
  tableDuplicateRowIds,
} from "../05_Operators/RowIdsOperator.ts";

// Fills every blank row ID on a fresh spreadsheet and flushes it, for the caller to catch; returns the duplicates in the ID columns it read.
export function fillBlankRowIds(): DuplicateRowIds[] {
  const ss = SpreadsheetNamed.init().fetchAllSheetProperties();
  const tableNames = tableNamesWithIdColumn().filter((tableName) =>
    hasLiveIdColumn(ss, tableName),
  );
  ss.fillMissingRowIds(tableNames);
  const duplicates = tableNames.flatMap((tableName) =>
    duplicatesOf(ss, tableName),
  );
  ss.batchUpdateGSheets();
  return duplicates;
}

// The sheet may lack a configured Table, or a Table its ID column until sync adds it back.
function hasLiveIdColumn(
  ss: SpreadsheetNamed,
  tableName: SheetNameWithIdColumn,
): boolean {
  if (!ss.raw.tableIdIsActive(getTableTraitByName(tableName, "tableId"))) {
    return false;
  }
  const table = ss.table(tableName);
  return table.raw.columnResolver.hasColumnId(
    table.schema.columnByName("id").columnId,
  );
}

// A minted ID is unique, so checking after the working fill finds what the read held.
function duplicatesOf(
  ss: SpreadsheetNamed,
  tableName: SheetNameWithIdColumn,
): DuplicateRowIds[] {
  const table = ss.table(tableName);
  return tableDuplicateRowIds({
    table: table.raw,
    tableKey: tableName,
    colIndex: table.column("id").identified.colIndex,
  });
}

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
  // A fixture or a fresh spreadsheet may lack a configured Table.
  const tableNames = tableNamesWithIdColumn().filter((tableName) =>
    ss.raw.tableIdIsActive(getTableTraitByName(tableName, "tableId")),
  );
  ss.fillMissingRowIds(tableNames);
  const duplicates = tableNames.flatMap((tableName) =>
    duplicatesOf(ss, tableName),
  );
  ss.batchUpdateGSheets();
  return duplicates;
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

import type { GoogleRequest } from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import { getTableTraitByName } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { SpreadsheetNamed } from "../04_SpreadsheetNamed/SpreadsheetNamed.ts";
import {
  type SheetNameWithIdColumn,
  tableNamesWithIdColumn,
} from "../04_SpreadsheetNamed/TableNameGroups.ts";
import {
  type DuplicateRowIds,
  duplicateRowIdsEntry,
  idColumnOf,
  tableDuplicateRowIds,
} from "../05_Operators/RowIdsOperator.ts";
import { DuplicateRowIdsRefusal } from "./DuplicateRowIdsRefusal.ts";

// Fills every blank row ID on a fresh spreadsheet and flushes it, for the caller to catch; returns the duplicates in the ID columns it read.
export function fillBlankRowIds(): DuplicateRowIds[] {
  const ss = SpreadsheetNamed.init().fetchAllSheetProperties();
  const tableNames = liveTableNamesOf(ss).filter((tableName) =>
    hasLiveIdColumn(ss, tableName),
  );
  ss.fillMissingRowIds(tableNames);
  const duplicates = tableNames.flatMap((tableName) =>
    duplicatesOf(ss, tableName),
  );
  ss.batchUpdateGSheets();
  return duplicates;
}

// Refused before the flush goes out: the snapshot keys cells by row ID, so it would keep only one row of each shared ID.
export function refuseWrittenDuplicates(
  duplicates: DuplicateRowIds[],
  requests: GoogleRequest[],
): void {
  const written = duplicates.filter(({ sheetGid }) =>
    writesToSheet(requests, sheetGid),
  );
  if (written.length > 0) {
    throw new DuplicateRowIdsRefusal(written.map(duplicateRowIdsEntry));
  }
}

// The sheet may lack a configured Table; a properties fetch carries no cells, so each live one's head rows are read here, for the ID column checks.
function liveTableNamesOf(ss: SpreadsheetNamed): SheetNameWithIdColumn[] {
  const tableNames = tableNamesWithIdColumn().filter((tableName) =>
    ss.raw.tableIdIsActive(getTableTraitByName(tableName, "tableId")),
  );
  for (const tableName of tableNames) {
    const { raw } = ss.table(tableName);
    raw.columnResolver.gatherFetchColumnIds();
    raw.headRow("header").gatherFetchFull();
  }
  ss.fetchAllPrepped();
  return tableNames;
}

// A Table may lack its ID column until sync adds it back; checked by column ID, which the fill's named lookup needs.
function hasLiveIdColumn(
  ss: SpreadsheetNamed,
  tableName: SheetNameWithIdColumn,
): boolean {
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
  const idColumn = idColumnOf(ss.table(tableName).raw, tableName);
  if (idColumn === undefined) return [];
  return tableDuplicateRowIds(idColumn);
}

// A request naming no sheet, as an all-sheets findReplace, may write to any.
function writesToSheet(requests: GoogleRequest[], sheetGid: number): boolean {
  return requests.some((request) => {
    const sheetIds = sheetIdsIn(request);
    return sheetIds.size === 0 || sheetIds.has(sheetGid);
  });
}

// Every sheetId a request names, at any depth: a range, a start cell or a Table's range.
function sheetIdsIn(value: unknown): Set<number> {
  if (typeof value !== "object" || value === null) return new Set();
  return new Set(
    Object.entries(value).flatMap(([key, inner]) => {
      if (key === "sheetId" && typeof inner === "number") return [inner];
      return [...sheetIdsIn(inner)];
    }),
  );
}

import { SheetIndex } from "../../00_Source/RawSource/SheetIndex.ts";
import { TableOrigin } from "../../01_SpreadsheetSchema/TableOrigin.ts";
import type { FakeCell, FakeTable } from "../fakeSheetsService.ts";
import { fakeCells } from "./fakeCells.ts";
import { type FakeSheetState, type FakeTableState } from "./fakeSpreadsheet.ts";

export type FakeTablePlacement = Pick<
  FakeTable,
  "startRowIndex" | "startColumnIndex"
>;

type GridRange = GoogleAppsScript.Sheets.Schema.GridRange;
type Table = GoogleAppsScript.Sheets.Schema.Table;
type TableColumnProperties =
  GoogleAppsScript.Sheets.Schema.TableColumnProperties;

export const fakeTables = {
  // Google's shape for a sheet's Tables, as `get` returns them and the grid view shows them.
  googleTables(sheet: FakeSheetState): Table[] | undefined {
    return toGoogleTables(sheet, sheet.tables);
  },
  // A filtered fetch returns only the Tables its ranges overlap.
  googleTablesOverlapping(
    sheet: FakeSheetState,
    filterRanges: readonly GridRange[],
  ): Table[] | undefined {
    const tables = sheet.tables.filter((table) =>
      filterRanges.some(
        (range) => range.sheetId === sheet.sheetId && overlaps(table, range),
      ),
    );
    return toGoogleTables(sheet, tables);
  },
  // Like Google: a column's name and rule come back only when the read's mask names them.
  maskedTables(
    tables: Table[] | undefined,
    fields: string | undefined,
  ): Table[] | undefined {
    if (fields === undefined) return tables;
    const hasColumnName = fields.includes("columnName");
    const hasValidationRule = fields.includes("dataValidationRule");
    return tables?.map((table) => ({
      ...table,
      columnProperties: table.columnProperties?.map(
        ({ columnName, dataValidationRule, ...column }) => ({
          ...column,
          ...(hasColumnName && columnName !== undefined ? { columnName } : {}),
          ...(hasValidationRule && dataValidationRule !== undefined
            ? { dataValidationRule }
            : {}),
        }),
      ),
    }));
  },
  origin({ startRowIndex, startColumnIndex }: FakeTablePlacement): TableOrigin {
    const expected = TableOrigin.expected();
    return new TableOrigin(
      SheetIndex.row(startRowIndex ?? expected.headerRowIndex),
      SheetIndex.col(startColumnIndex ?? expected.startColIndex),
    );
  },
};

function toGoogleTables(
  sheet: FakeSheetState,
  tables: readonly FakeTableState[],
): Table[] | undefined {
  if (tables.length === 0) return undefined;
  return tables.map((table) => ({
    tableId: table.tableId,
    ...(table.name !== undefined ? { name: table.name } : {}),
    range: {
      // Google omits a zero sheetId: docs/sheets-behaviour.md#empty-lists-and-zero-valued-fields.
      ...(sheet.sheetId !== 0 ? { sheetId: sheet.sheetId } : {}),
      startRowIndex: table.startRowIndex,
      endRowIndex: table.endRowIndex,
      startColumnIndex: table.startColumnIndex,
      endColumnIndex: table.endColumnIndex,
    },
    columnProperties: columnProperties(sheet, table),
  }));
}

// An absent bound on the filter is unbounded, as in a Sheets GridRange.
function overlaps(table: FakeTableState, range: GridRange): boolean {
  return (
    table.startRowIndex < (range.endRowIndex ?? Infinity) &&
    (range.startRowIndex ?? 0) < table.endRowIndex &&
    table.startColumnIndex < (range.endColumnIndex ?? Infinity) &&
    (range.startColumnIndex ?? 0) < table.endColumnIndex
  );
}

function columnProperties(
  sheet: FakeSheetState,
  table: FakeTableState,
): TableColumnProperties[] | undefined {
  const {
    columnValidationValues = {},
    columnValidationConditionTypes = {},
    columnTypes = {},
    startColumnIndex,
    endColumnIndex,
  } = table;
  if (endColumnIndex <= startColumnIndex) {
    return undefined;
  }
  const headerRow = sheet.rows[table.startRowIndex] ?? [];
  return Array.from(
    { length: endColumnIndex - startColumnIndex },
    (_, tableRelativeIndex) => {
      const colIndex = startColumnIndex + tableRelativeIndex;
      const colProps: TableColumnProperties = {};
      if (tableRelativeIndex !== 0) {
        colProps.columnIndex = tableRelativeIndex;
      }
      const columnName = headerName(headerRow[colIndex]);
      if (columnName !== undefined) {
        colProps.columnName = columnName;
      }
      const columnType = columnTypes[colIndex];
      if (columnType !== undefined && columnType !== "") {
        colProps.columnType = columnType;
      }
      const values = columnValidationValues[colIndex];
      const conditionType = columnValidationConditionTypes[colIndex];
      const hasConditionType =
        conditionType !== undefined && conditionType !== "";
      if (values || hasConditionType) {
        colProps.dataValidationRule = {
          condition: {
            ...(hasConditionType ? { type: conditionType } : {}),
            ...(values
              ? {
                  values: values.map((userEnteredValue) => ({
                    userEnteredValue,
                  })),
                }
              : {}),
          },
        };
      }
      return colProps;
    },
  );
}

function headerName(cell: FakeCell | undefined): string | undefined {
  const value = cell === undefined ? null : fakeCells.value(cell);
  return typeof value === "string" && value !== "" ? value : undefined;
}

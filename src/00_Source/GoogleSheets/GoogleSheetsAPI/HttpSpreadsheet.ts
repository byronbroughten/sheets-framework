import type { TableColumnValidationRule } from "../../RawSource/RawSource.ts";
import type { GoogleBatchUpdateResponse } from "../GoogleSheetsAPI.ts";
import {
  SpreadsheetWire,
  type SpreadsheetWireProps,
} from "./SpreadsheetWire.ts";

// A cell as values:batchGet gives it under FORMULA: a formula's text, else its unformatted value.
export type SheetValue = string | number | boolean;

// A values:batchGet reply under majorDimension=COLUMNS: each range's columns.
interface ColumnValueRanges {
  valueRanges?: { values?: SheetValue[][] }[];
}

export type HttpSpreadsheetProps = SpreadsheetWireProps;

export interface TableRange {
  startRowIndex: number;
  endRowIndex: number;
  startColumnIndex: number;
  endColumnIndex: number;
}

// A Table column's properties as Google holds them; columnIndex counts from the Table's first column.
export interface TabTableColumn {
  columnIndex: number;
  columnName?: string;
  columnType?: string;
  rule?: TableColumnValidationRule;
}

// A Table's ID, its range, header row first, and its columns' properties.
export interface TabTable {
  tableId: string;
  range: TableRange;
  columnProperties: TabTableColumn[];
}

// A tab's ID, title, grid size and Tables.
export interface TabGrid {
  sheetGid: number;
  title: string;
  rowCount: number;
  columnCount: number;
  tables: TabTable[];
}

// A tab and the first row a format read covers of it.
export interface TabFormatRead {
  sheetGid: number;
  startRowIndex: number;
}

// A number format as entered on a cell, never one its effective format takes from the spreadsheet's default.
export interface EnteredNumberFormat {
  type: string;
  pattern?: string;
}

export interface FormatCell {
  value?: SheetValue;
  numberFormat?: EnteredNumberFormat;
}

// A tab's Tables and cells, by absolute row and column; a cell the reply left out is missing.
export interface TabFormatCells {
  sheetGid: number;
  tables: TabTable[];
  cells: FormatCell[][];
}

interface SheetsReply {
  sheets?: GoogleSheet[];
}

type GoogleSheet = GoogleAppsScript.Sheets.Schema.Sheet;
type GoogleGridData = GoogleAppsScript.Sheets.Schema.GridData;
type GoogleCellData = GoogleAppsScript.Sheets.Schema.CellData;
type GoogleTable = GoogleAppsScript.Sheets.Schema.Table;
type GoogleTableColumn = GoogleAppsScript.Sheets.Schema.TableColumnProperties;

const tableFields =
  "tables(tableId,range,columnProperties(columnIndex,columnName,columnType,dataValidationRule(condition(type,values(userEnteredValue)))))";

const formatFields =
  "sheets(properties(sheetId),tables(tableId,range),data(startRow,startColumn,rowData(values(effectiveValue,userEnteredFormat(numberFormat)))))";

export class HttpSpreadsheet {
  private wire: SpreadsheetWire;
  constructor(props: HttpSpreadsheetProps) {
    this.wire = SpreadsheetWire.init(props);
  }
  static init(props: HttpSpreadsheetProps): HttpSpreadsheet {
    return new HttpSpreadsheet(props);
  }
  // One values:batchGet, each range's column from its first row; Google trims a column's trailing blanks.
  columnValues(a1Ranges: string[]): SheetValue[][] {
    return this.rangeColumns(a1Ranges).map((columns) => columns[0] ?? []);
  }
  // One values:batchGet, each range as its columns; a range's trailing blank columns and each column's trailing blanks are trimmed.
  rangeColumns(a1Ranges: string[]): SheetValue[][][] {
    const query = [
      ...a1Ranges.map((range) => `ranges=${encodeURIComponent(range)}`),
      "majorDimension=COLUMNS",
      "valueRenderOption=FORMULA",
      "dateTimeRenderOption=SERIAL_NUMBER",
    ].join("&");
    const { valueRanges = [] } = this.wire.send<ColumnValueRanges>({
      method: "GET",
      url: `${this.wire.url({ suffix: "/values:batchGet" })}?${query}`,
      body: null,
    });
    return a1Ranges.map((_, index) => valueRanges[index]?.values ?? []);
  }
  // One GET of every tab's ID, title, grid size and Tables, their column properties included.
  tabGrids(): TabGrid[] {
    const fields = `sheets(properties(sheetId,title,gridProperties(rowCount,columnCount)),${tableFields})`;
    const { sheets = [] } = this.wire.send<SheetsReply>({
      method: "GET",
      url: this.wire.url({ fields }),
      body: null,
    });
    return sheets.map(({ properties, tables = [] }) => ({
      sheetGid: properties?.sheetId ?? 0,
      title: properties?.title ?? "",
      rowCount: properties?.gridProperties?.rowCount ?? 0,
      columnCount: properties?.gridProperties?.columnCount ?? 0,
      tables: tables.map(tabTable),
    }));
  }
  // One getByDataFilter of each tab from its start row down: its Tables, and each cell's effective value and entered number format.
  tabFormatCells(reads: TabFormatRead[]): TabFormatCells[] {
    const { sheets = [] } = this.wire.send<SheetsReply>({
      method: "POST",
      url: this.wire.url({ suffix: ":getByDataFilter", fields: formatFields }),
      body: JSON.stringify({
        includeGridData: true,
        dataFilters: reads.map(({ sheetGid, startRowIndex }) => ({
          gridRange: { sheetId: sheetGid, startRowIndex },
        })),
      }),
    });
    return reads.map(({ sheetGid }) => {
      const sheet = sheets.find(
        ({ properties }) => (properties?.sheetId ?? 0) === sheetGid,
      );
      return {
        sheetGid,
        tables: (sheet?.tables ?? []).map(tabTable),
        cells: formatCells(sheet?.data ?? []),
      };
    });
  }
  // One batchUpdate, past the host's flush gate: for a caller that is itself the undo of a gated send.
  batchUpdate(
    requests: GoogleAppsScript.Sheets.Schema.Request[],
  ): GoogleBatchUpdateResponse {
    return this.wire.postBatchUpdate({ requests });
  }
}

function tabTable({
  tableId,
  range,
  columnProperties = [],
}: GoogleTable): TabTable {
  return {
    tableId: tableId ?? "",
    range: {
      startRowIndex: range?.startRowIndex ?? 0,
      endRowIndex: range?.endRowIndex ?? 0,
      startColumnIndex: range?.startColumnIndex ?? 0,
      endColumnIndex: range?.endColumnIndex ?? 0,
    },
    columnProperties: columnProperties.map(tabTableColumn),
  };
}

// Google omits a zero columnIndex, as it omits other zero-valued fields.
function tabTableColumn({
  columnIndex,
  columnName,
  columnType,
  dataValidationRule,
}: GoogleTableColumn): TabTableColumn {
  const condition = dataValidationRule?.condition;
  const values = (condition?.values ?? []).flatMap(({ userEnteredValue }) =>
    userEnteredValue === undefined ? [] : [userEnteredValue],
  );
  return {
    columnIndex: columnIndex ?? 0,
    ...(columnName !== undefined ? { columnName } : {}),
    ...(columnType !== undefined ? { columnType } : {}),
    ...(condition?.type !== undefined
      ? { rule: { condition: condition.type, values } }
      : {}),
  };
}

// Google omits a zero startRow or startColumn.
function formatCells(blocks: GoogleGridData[]): FormatCell[][] {
  const cells: FormatCell[][] = [];
  for (const { startRow = 0, startColumn = 0, rowData = [] } of blocks) {
    for (const [rowOffset, { values = [] }] of rowData.entries()) {
      const row = (cells[startRow + rowOffset] ??= []);
      for (const [colOffset, cell] of values.entries()) {
        row[startColumn + colOffset] = formatCell(cell);
      }
    }
  }
  return cells;
}

function formatCell({
  effectiveValue,
  userEnteredFormat,
}: GoogleCellData): FormatCell {
  const value =
    effectiveValue?.stringValue ??
    effectiveValue?.numberValue ??
    effectiveValue?.boolValue;
  const { type, pattern } = userEnteredFormat?.numberFormat ?? {};
  return {
    ...(value !== undefined ? { value } : {}),
    ...(type !== undefined
      ? {
          numberFormat: { type, ...(pattern !== undefined ? { pattern } : {}) },
        }
      : {}),
  };
}

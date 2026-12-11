import { describe, expect, it, vi } from "vitest";

import { stubScriptAndSpreadsheetApp } from "../../testSupport/fakeAppsScriptGlobals.ts";
import type {
  AddCheckboxValidationOperation,
  AddSheetOperation,
  AddTableOperation,
  BoundedGridRange,
  LocalWriteOperation,
} from "../RawSource/RawSource.ts";
import type { RgbColor } from "../RawSource/RgbColor.ts";
import { SheetIndex } from "../RawSource/SheetIndex.ts";
import {
  googleRawRequest,
  type GoogleRequest,
  GoogleSheetsAPI,
  type SheetsHttpRead,
  type SheetsHttpRequest,
} from "./GoogleSheetsAPI.ts";

const spreadsheetId = "spreadsheet-under-test";
const lightGreen: RgbColor = { red: 0.851, green: 0.918, blue: 0.827 };

const addSheetOperation: AddSheetOperation = {
  kind: "addSheet",
  sheetId: 555,
  title: "Spreadsheet Config",
  rowCount: 20,
  columnCount: 6,
};
const addTableOperation: AddTableOperation = {
  kind: "addTable",
  tableId: "tbl-0a1b2c3d4e",
  name: "spreadsheetConfig",
  range: {
    sheetId: 555,
    startRowIndex: SheetIndex.row(2),
    endRowIndex: SheetIndex.row(5),
    startColumnIndex: SheetIndex.col(1),
    endColumnIndex: SheetIndex.col(3),
  },
  columnProperties: [
    { columnIndex: 1, columnName: "Name", columnType: "TEXT" },
    { columnIndex: 2, columnName: "Amount", columnType: "CURRENCY" },
  ],
};
const checkboxValidationOperation: AddCheckboxValidationOperation = {
  kind: "addCheckboxValidation",
  range: {
    sheetId: 555,
    startRowIndex: SheetIndex.row(1),
    endRowIndex: SheetIndex.row(2),
    startColumnIndex: SheetIndex.col(3),
    endColumnIndex: SheetIndex.col(4),
  },
};

type BatchUpdateRequest =
  GoogleAppsScript.Sheets.Schema.BatchUpdateSpreadsheetRequest;

function recordingSheets({
  payload = {
    sheets: [],
  },
  batchUpdateResponse = () => ({}),
}: {
  payload?: GoogleAppsScript.Sheets.Schema.Spreadsheet;
  batchUpdateResponse?: (
    resource: BatchUpdateRequest,
  ) => GoogleAppsScript.Sheets.Schema.BatchUpdateSpreadsheetResponse;
} = {}) {
  const batchUpdateCalls: BatchUpdateRequest[] = [];
  const getByDataFilterCalls: object[] = [];
  const getByDataFilterFields: (string | undefined)[] = [];
  const getCalls: { spreadsheetId: string; fields?: string }[] = [];
  const requestedIds: string[] = [];
  const sheets = {
    Spreadsheets: {
      get: (spreadsheetId: string, optionalArgs?: { fields?: string }) => {
        requestedIds.push(spreadsheetId);
        getCalls.push({ spreadsheetId, fields: optionalArgs?.fields });
        return payload;
      },
      // eslint-disable-next-line style/parameter-shape -- a fake of Apps Script's Advanced Sheets service, whose signature it keeps.
      getByDataFilter: (
        resource: object,
        spreadsheetId: string,
        optionalArgs?: { fields?: string },
      ) => {
        requestedIds.push(spreadsheetId);
        getByDataFilterCalls.push(resource);
        getByDataFilterFields.push(optionalArgs?.fields);
        return payload;
      },
      batchUpdate: (resource: BatchUpdateRequest, spreadsheetId: string) => {
        requestedIds.push(spreadsheetId);
        batchUpdateCalls.push(resource);
        return batchUpdateResponse(resource);
      },
    },
  };
  return {
    api: GoogleSheetsAPI.init({
      sheets,
      spreadsheetId,
      host: "appsScript",
      isDropdownStyleResetRefused: true,
    }),
    batchUpdateCalls,
    getByDataFilterCalls,
    getByDataFilterFields,
    getCalls,
    requestedIds,
  };
}

describe("GoogleSheetsAPI write mapping", () => {
  it("maps each local operation kind onto the Google request used today", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    const operations: LocalWriteOperation[] = [
      {
        kind: "fillColumn",
        sheetId: 111,
        colIndex: SheetIndex.col(2),
        startRowIndex: SheetIndex.row(4),
        endRowIndex: SheetIndex.row(6),
        value: "x",
        backgroundColor: lightGreen,
      },
      {
        kind: "fillColumn",
        sheetId: 111,
        colIndex: SheetIndex.col(2),
        startRowIndex: SheetIndex.row(4),
        endRowIndex: SheetIndex.row(6),
        formula: "=A4",
      },
      {
        kind: "fillCell",
        sheetId: 111,
        rowIndex: SheetIndex.row(5),
        colIndex: SheetIndex.col(2),
        value: "y",
      },
      {
        kind: "fillCell",
        sheetId: 111,
        rowIndex: SheetIndex.row(5),
        colIndex: SheetIndex.col(2),
        formula: "=B5",
        backgroundColor: lightGreen,
      },
      {
        kind: "findReplace",
        terms: { find: "a", replacement: "b" },
        scope: { allSheets: true },
      },
      {
        kind: "deleteTableRows",
        range: {
          sheetId: 111,
          startRowIndex: SheetIndex.row(8),
          endRowIndex: SheetIndex.row(9),
          startColumnIndex: SheetIndex.col(1),
          endColumnIndex: SheetIndex.col(4),
        },
      },
      {
        kind: "sortTable",
        range: {
          sheetId: 111,
          startRowIndex: SheetIndex.row(4),
          endRowIndex: SheetIndex.row(7),
          startColumnIndex: SheetIndex.col(0),
          endColumnIndex: SheetIndex.col(3),
        },
        colIdxToSortBy: SheetIndex.col(1),
        sortOrder: "ASCENDING",
      },
      {
        kind: "addProtectedRange",
        protection: {
          kind: "warning",
          range: {
            sheetId: 111,
            startRowIndex: SheetIndex.row(4),
            endRowIndex: SheetIndex.row(5),
            startColumnIndex: SheetIndex.col(0),
            endColumnIndex: SheetIndex.col(1),
          },
          description: "floor",
          users: [],
          groups: [],
          unprotectedRanges: [],
        },
      },
      { kind: "deleteProtectedRange", sheetId: 111, protectedRangeId: 7 },
      {
        kind: "renameSheet",
        sheetId: 111,
        title: "Spreadsheet Config",
      },
      { kind: "renameTable", tableId: "tbl", name: "spreadsheetConfig" },
      {
        kind: "setTableColumnProperties",
        tableId: "tbl",
        columnProperties: [
          {
            columnIndex: 2,
            columnName: "Amount",
            columnType: "TEXT",
          },
        ],
      },
      {
        kind: "raw",
        request: googleRawRequest({ updateTable: { table: { tableId: "t" } } }),
      },
    ];

    api.flush(operations);

    expect(batchUpdateCalls[0]?.requests).toEqual([
      {
        repeatCell: {
          range: {
            sheetId: 111,
            startRowIndex: 4,
            endRowIndex: 6,
            startColumnIndex: 2,
            endColumnIndex: 3,
          },
          cell: {
            userEnteredValue: { stringValue: "x" },
            userEnteredFormat: { backgroundColor: lightGreen },
          },
          fields: "userEnteredValue,userEnteredFormat.backgroundColor",
        },
      },
      {
        pasteData: {
          coordinate: { sheetId: 111, rowIndex: 4, columnIndex: 2 },
          data: `"=A4"\n"=A4"`,
          delimiter: "\t",
          type: "PASTE_FORMULA",
        },
      },
      {
        updateCells: {
          range: {
            sheetId: 111,
            startRowIndex: 5,
            endRowIndex: 6,
            startColumnIndex: 2,
            endColumnIndex: 3,
          },
          rows: [{ values: [{ userEnteredValue: { stringValue: "y" } }] }],
          fields: "userEnteredValue",
        },
      },
      {
        pasteData: {
          coordinate: { sheetId: 111, rowIndex: 5, columnIndex: 2 },
          data: `"=B5"`,
          delimiter: "\t",
          type: "PASTE_FORMULA",
        },
      },
      {
        updateCells: {
          range: {
            sheetId: 111,
            startRowIndex: 5,
            endRowIndex: 6,
            startColumnIndex: 2,
            endColumnIndex: 3,
          },
          rows: [
            {
              values: [{ userEnteredFormat: { backgroundColor: lightGreen } }],
            },
          ],
          fields: "userEnteredFormat.backgroundColor",
        },
      },
      { findReplace: { find: "a", replacement: "b", allSheets: true } },
      {
        deleteRange: {
          range: {
            sheetId: 111,
            startRowIndex: 8,
            endRowIndex: 9,
            startColumnIndex: 1,
            endColumnIndex: 4,
          },
          shiftDimension: "ROWS",
        },
      },
      {
        sortRange: {
          range: {
            sheetId: 111,
            startRowIndex: 4,
            endRowIndex: 7,
            startColumnIndex: 0,
            endColumnIndex: 3,
          },
          sortSpecs: [{ dimensionIndex: 1, sortOrder: "ASCENDING" }],
        },
      },
      {
        addProtectedRange: {
          protectedRange: {
            range: {
              sheetId: 111,
              startRowIndex: 4,
              endRowIndex: 5,
              startColumnIndex: 0,
              endColumnIndex: 1,
            },
            description: "floor",
            warningOnly: true,
          },
        },
      },
      { deleteProtectedRange: { protectedRangeId: 7 } },
      {
        updateSheetProperties: {
          properties: { sheetId: 111, title: "Spreadsheet Config" },
          fields: "title",
        },
      },
      {
        updateTable: {
          table: { tableId: "tbl", name: "spreadsheetConfig" },
          fields: "name",
        },
      },
      {
        updateTable: {
          table: {
            tableId: "tbl",
            columnProperties: [
              { columnIndex: 2, columnName: "Amount", columnType: "TEXT" },
            ],
          },
          fields: "columnProperties",
        },
      },
      { updateTable: { table: { tableId: "t" } } },
    ]);
  });

  it("sends no batchUpdate when the write list is empty", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([]);

    expect(batchUpdateCalls).toEqual([]);
  });

  it("maps a boolean rule onto addConditionalFormatRule without alpha", () => {
    const { api, batchUpdateCalls } = recordingSheets();
    const pink = { red: 244 / 255, green: 204 / 255, blue: 204 / 255 };

    api.flush([
      {
        kind: "addConditionalFormatRule",
        index: 0,
        rule: {
          kind: "boolean",
          ranges: [
            {
              sheetId: 111,
              startRowIndex: SheetIndex.row(4),
              endRowIndex: SheetIndex.row(11),
              startColumnIndex: SheetIndex.col(2),
              endColumnIndex: SheetIndex.col(3),
            },
          ],
          condition: { type: "NUMBER_EQ", value: true },
          format: {
            backgroundColor: pink,
            foregroundColor: { red: 0.4, green: 0.4, blue: 0.4 },
          },
        },
      },
    ]);

    expect(batchUpdateCalls[0]?.requests).toEqual([
      {
        addConditionalFormatRule: {
          index: 0,
          rule: {
            ranges: [
              {
                sheetId: 111,
                startRowIndex: 4,
                endRowIndex: 11,
                startColumnIndex: 2,
                endColumnIndex: 3,
              },
            ],
            booleanRule: {
              condition: {
                type: "NUMBER_EQ",
                values: [{ userEnteredValue: "TRUE" }],
              },
              format: {
                backgroundColor: pink,
                textFormat: {
                  foregroundColor: { red: 0.4, green: 0.4, blue: 0.4 },
                },
              },
            },
          },
        },
      },
    ]);
    expect(
      batchUpdateCalls[0]?.requests?.[0]?.addConditionalFormatRule?.rule
        ?.booleanRule?.format?.backgroundColor,
    ).not.toHaveProperty("alpha");
  });

  it("stringifies a false condition value as Sheets' FALSE literal", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([
      {
        kind: "addConditionalFormatRule",
        index: 0,
        rule: {
          kind: "boolean",
          ranges: [
            {
              sheetId: 111,
              startRowIndex: SheetIndex.row(4),
              endRowIndex: SheetIndex.row(5),
              startColumnIndex: SheetIndex.col(0),
              endColumnIndex: SheetIndex.col(1),
            },
          ],
          condition: { type: "NUMBER_EQ", value: false },
          format: { backgroundColor: { red: 1 } },
        },
      },
    ]);

    expect(
      batchUpdateCalls[0]?.requests?.[0]?.addConditionalFormatRule?.rule
        ?.booleanRule?.condition?.values,
    ).toEqual([{ userEnteredValue: "FALSE" }]);
  });

  it("maps an update by sheet and index, converting the rule as an add does", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([
      {
        kind: "updateConditionalFormatRule",
        sheetId: 111,
        index: 2,
        rule: {
          kind: "boolean",
          ranges: [
            {
              sheetId: 111,
              startRowIndex: SheetIndex.row(4),
              endRowIndex: SheetIndex.row(5),
              startColumnIndex: SheetIndex.col(0),
              endColumnIndex: SheetIndex.col(1),
            },
          ],
          condition: { type: "CUSTOM_FORMULA", formula: "=$B5=FALSE" },
          format: { backgroundColor: { red: 1 } },
        },
      },
    ]);

    expect(batchUpdateCalls[0]?.requests).toEqual([
      {
        updateConditionalFormatRule: {
          sheetId: 111,
          index: 2,
          rule: {
            ranges: [
              {
                sheetId: 111,
                startRowIndex: 4,
                endRowIndex: 5,
                startColumnIndex: 0,
                endColumnIndex: 1,
              },
            ],
            booleanRule: {
              condition: {
                type: "CUSTOM_FORMULA",
                values: [{ userEnteredValue: "=$B5=FALSE" }],
              },
              format: { backgroundColor: { red: 1 } },
            },
          },
        },
      },
    ]);
  });

  it("passes a custom formula through unchanged and maps a delete by sheet and index", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([
      {
        kind: "deleteConditionalFormatRule",
        sheetId: 111,
        index: 3,
      },
      {
        kind: "addConditionalFormatRule",
        index: 0,
        rule: {
          kind: "boolean",
          ranges: [
            {
              sheetId: 111,
              startRowIndex: SheetIndex.row(4),
              endRowIndex: SheetIndex.row(5),
              startColumnIndex: SheetIndex.col(0),
              endColumnIndex: SheetIndex.col(1),
            },
          ],
          condition: { type: "CUSTOM_FORMULA", formula: "=$B5=FALSE" },
          format: { backgroundColor: { red: 1 } },
        },
      },
    ]);

    expect(batchUpdateCalls[0]?.requests).toEqual([
      {
        deleteConditionalFormatRule: { sheetId: 111, index: 3 },
      },
      {
        addConditionalFormatRule: {
          index: 0,
          rule: {
            ranges: [
              {
                sheetId: 111,
                startRowIndex: 4,
                endRowIndex: 5,
                startColumnIndex: 0,
                endColumnIndex: 1,
              },
            ],
            booleanRule: {
              condition: {
                type: "CUSTOM_FORMULA",
                values: [{ userEnteredValue: "=$B5=FALSE" }],
              },
              format: { backgroundColor: { red: 1 } },
            },
          },
        },
      },
    ]);
  });

  it("passes an ordered raw request through last", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([
      {
        kind: "fillCell",
        sheetId: 111,
        rowIndex: SheetIndex.row(1),
        colIndex: SheetIndex.col(0),
        value: "a",
      },
      {
        kind: "raw",
        request: googleRawRequest({ updateTable: { table: { tableId: "t" } } }),
      },
    ]);

    expect(
      (batchUpdateCalls[0]?.requests ?? []).map(
        (request) => Object.keys(request)[0],
      ),
    ).toEqual(["updateCells", "updateTable"]);
  });

  it("maps an add-sheet operation onto one addSheet request carrying its sheetId, title and grid size", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([addSheetOperation]);

    expect(batchUpdateCalls[0]?.requests).toEqual([
      {
        addSheet: {
          properties: {
            sheetId: 555,
            title: "Spreadsheet Config",
            gridProperties: { rowCount: 20, columnCount: 6 },
          },
        },
      },
    ]);
  });

  it("maps an add-Table operation onto an addTable keyed by its tableId, then an updateTable carrying its columns", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([addTableOperation]);

    expect(batchUpdateCalls[0]?.requests).toEqual([
      {
        addTable: {
          table: {
            tableId: "tbl-0a1b2c3d4e",
            name: "spreadsheetConfig",
            range: addTableOperation.range,
          },
        },
      },
      {
        updateTable: {
          table: {
            tableId: "tbl-0a1b2c3d4e",
            columnProperties: addTableOperation.columnProperties,
          },
          fields: "columnProperties",
        },
      },
    ]);
  });

  it("sends an added Table's dropdown column with its values as the column's validation rule", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([
      {
        ...addTableOperation,
        columnProperties: [
          {
            columnIndex: 0,
            columnName: "Status",
            columnType: "DROPDOWN",
            dataValidationRule: {
              condition: "ONE_OF_LIST",
              values: ["a", "b"],
            },
          },
        ],
      },
    ]);

    expect(batchUpdateCalls[0]?.requests?.[1]).toEqual({
      updateTable: {
        table: {
          tableId: "tbl-0a1b2c3d4e",
          columnProperties: [
            {
              columnIndex: 0,
              columnName: "Status",
              columnType: "DROPDOWN",
              dataValidationRule: {
                condition: {
                  type: "ONE_OF_LIST",
                  values: [
                    { userEnteredValue: "a" },
                    { userEnteredValue: "b" },
                  ],
                },
              },
            },
          ],
        },
        fields: "columnProperties",
      },
    });
  });

  it("maps a delete-Table operation onto a deleteTable, then a clear of its head-row cells' values and validation", () => {
    const { api, batchUpdateCalls } = recordingSheets();
    const headRows = {
      sheetId: 555,
      startRowIndex: SheetIndex.row(0),
      endRowIndex: SheetIndex.row(3),
      startColumnIndex: SheetIndex.col(0),
      endColumnIndex: SheetIndex.col(4),
    };

    api.flush([{ kind: "deleteTable", tableId: "tbl-0a1b2c3d4e", headRows }]);

    expect(batchUpdateCalls[0]?.requests).toEqual([
      { deleteTable: { tableId: "tbl-0a1b2c3d4e" } },
      {
        updateCells: {
          range: headRows,
          fields: "userEnteredValue,dataValidation",
        },
      },
    ]);
  });

  it("maps a delete-sheet operation onto a deleteSheet of its GID", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([
      { kind: "deleteSheet", sheetId: 555, tableIds: ["tbl-0a1b2c3d4e"] },
    ]);

    expect(batchUpdateCalls[0]?.requests).toEqual([
      { deleteSheet: { sheetId: 555 } },
    ]);
  });

  it("maps a hide-sheet-column operation onto a hiddenByUser update of that one column", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([
      {
        kind: "hideSheetColumn",
        sheetId: 555,
        columnIndex: SheetIndex.col(1),
      },
    ]);

    expect(batchUpdateCalls[0]?.requests).toEqual([
      {
        updateDimensionProperties: {
          range: {
            sheetId: 555,
            dimension: "COLUMNS",
            startIndex: 1,
            endIndex: 2,
          },
          properties: { hiddenByUser: true },
          fields: "hiddenByUser",
        },
      },
    ]);
  });

  it("maps an add-sheet and an add-Table handed together onto three requests in that order, and nothing else", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([addSheetOperation, addTableOperation]);

    expect(batchUpdateCalls).toHaveLength(1);
    expect(
      (batchUpdateCalls[0]?.requests ?? []).map((request) =>
        Object.keys(request),
      ),
    ).toEqual([["addSheet"], ["addTable"], ["updateTable"]]);
  });

  it("maps a checkbox-validation operation onto one setDataValidation with a BOOLEAN condition over its range", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([checkboxValidationOperation]);

    expect(batchUpdateCalls[0]?.requests).toEqual([
      {
        setDataValidation: {
          range: checkboxValidationOperation.range,
          rule: { condition: { type: "BOOLEAN" } },
        },
      },
    ]);
  });

  it("keeps a checkbox validation after the add-sheet it is handed behind", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([addSheetOperation, checkboxValidationOperation]);

    expect(
      (batchUpdateCalls[0]?.requests ?? []).map((request) =>
        Object.keys(request),
      ),
    ).toEqual([["addSheet"], ["setDataValidation"]]);
  });
});

describe("GoogleSheetsAPI Table-bounded write mapping", () => {
  const tableBand: BoundedGridRange = {
    sheetId: 111,
    startRowIndex: SheetIndex.row(6),
    endRowIndex: SheetIndex.row(8),
    startColumnIndex: SheetIndex.col(0),
    endColumnIndex: SheetIndex.col(3),
  };
  const modelRow: BoundedGridRange = {
    ...tableBand,
    startRowIndex: SheetIndex.row(5),
    endRowIndex: SheetIndex.row(6),
  };
  const widenedTable: BoundedGridRange = {
    ...tableBand,
    startRowIndex: SheetIndex.row(3),
  };

  it("maps row and column grid growth, a bounded insert, a Table widen, a bounded delete, and both copies onto Google's requests in order", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([
      {
        kind: "appendDimension",
        sheetId: 111,
        dimension: "ROWS",
        addedCount: 2,
      },
      {
        kind: "appendDimension",
        sheetId: 111,
        dimension: "COLUMNS",
        addedCount: 1,
      },
      { kind: "insertRange", range: tableBand, shiftDimension: "ROWS" },
      { kind: "updateTableRange", tableId: "tbl", range: widenedTable },
      {
        kind: "copyPaste",
        source: modelRow,
        destination: tableBand,
        pasteType: "PASTE_FORMAT",
      },
      {
        kind: "copyPaste",
        source: modelRow,
        destination: tableBand,
        pasteType: "PASTE_DATA_VALIDATION",
      },
      { kind: "deleteRange", range: tableBand, shiftDimension: "COLUMNS" },
    ]);

    expect(batchUpdateCalls).toEqual([
      {
        requests: [
          {
            appendDimension: { sheetId: 111, dimension: "ROWS", length: 2 },
          },
          {
            appendDimension: { sheetId: 111, dimension: "COLUMNS", length: 1 },
          },
          { insertRange: { range: tableBand, shiftDimension: "ROWS" } },
          {
            updateTable: {
              table: { tableId: "tbl", range: widenedTable },
              fields: "range",
            },
          },
          {
            copyPaste: {
              source: modelRow,
              destination: tableBand,
              pasteType: "PASTE_FORMAT",
              pasteOrientation: "NORMAL",
            },
          },
          {
            copyPaste: {
              source: modelRow,
              destination: tableBand,
              pasteType: "PASTE_DATA_VALIDATION",
              pasteOrientation: "NORMAL",
            },
          },
          { deleteRange: { range: tableBand, shiftDimension: "COLUMNS" } },
        ],
      },
    ]);
  });

  it("maps a cut onto one PASTE_NORMAL cutPaste to the destination's top-left cell", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([
      {
        kind: "cutPaste",
        source: tableBand,
        destination: {
          sheetId: 111,
          rowIndex: SheetIndex.row(2),
          columnIndex: SheetIndex.col(5),
        },
      },
    ]);

    expect(batchUpdateCalls[0]?.requests).toEqual([
      {
        cutPaste: {
          source: tableBand,
          destination: { sheetId: 111, rowIndex: 2, columnIndex: 5 },
          pasteType: "PASTE_NORMAL",
        },
      },
    ]);
  });
});

describe("GoogleSheetsAPI payload mapping", () => {
  it("maps a Google spreadsheet payload onto the Raw-facing snapshot", () => {
    const { api } = recordingSheets({
      payload: {
        sheets: [
          {
            properties: { sheetId: 111, title: "Records" },
            tables: [
              {
                tableId: "tbl",
                range: {
                  startRowIndex: 3,
                  endRowIndex: 11,
                  startColumnIndex: 0,
                  endColumnIndex: 5,
                },
                columnProperties: [
                  {
                    columnIndex: 1,
                    columnType: "CURRENCY",
                    dataValidationRule: {
                      condition: {
                        type: "ONE_OF_LIST",
                        values: [{ userEnteredValue: "Open" }],
                      },
                    },
                  },
                ],
              },
            ],
            data: [
              {
                startColumn: 0,
                startRow: 4,
                columnMetadata: [{}, {}],
                rowData: [
                  {
                    values: [
                      { effectiveValue: { stringValue: "id-1" } },
                      {
                        effectiveValue: { numberValue: 12 },
                        userEnteredValue: { formulaValue: "=A4" },
                        effectiveFormat: { numberFormat: { type: "CURRENCY" } },
                        dataValidation: {
                          condition: { type: "NUMBER_GREATER" },
                        },
                      },
                    ],
                  },
                ],
              },
            ],
          },
        ],
      },
    });

    expect(api.fetchSheetProperties()).toEqual({
      timeZone: null,
      sheets: [
        {
          sheetGid: 111,
          title: "Records",
          tabProperties: {
            color: undefined,
            hidden: false,
            frozenRows: 0,
            frozenColumns: 0,
          },
          tables: [
            {
              tableId: "tbl",
              name: "",
              startRowIndex: 3,
              endRowIndex: 11,
              startColumnIndex: 0,
              endColumnIndex: 5,
              columnProperties: [
                {
                  columnIndex: 1,
                  columnType: "CURRENCY",
                  dataValidationValues: ["Open"],
                  dataValidationConditionType: "ONE_OF_LIST",
                },
              ],
            },
          ],
          gridBlocks: [
            {
              startColumn: 0,
              startRow: 4,
              columnCount: 2,
              rows: [
                {
                  cells: [
                    {
                      value: "id-1",
                      isFormula: false,
                      numberFormatType: undefined,
                      dataValidationConditionType: undefined,
                    },
                    {
                      value: 12,
                      isFormula: true,
                      formula: "=A4",
                      numberFormatType: "CURRENCY",
                      dataValidationConditionType: "NUMBER_GREATER",
                    },
                  ],
                },
              ],
            },
          ],
        },
      ],
    });
  });

  it("reads a sheet's row count from its grid properties, and leaves it out when Google does", () => {
    const { api } = recordingSheets({
      payload: {
        sheets: [
          { properties: { sheetId: 111, gridProperties: { rowCount: 514 } } },
          { properties: { sheetId: 222 } },
        ],
      },
    });

    expect(
      api.fetchSheetProperties().sheets.map((sheet) => sheet.rowCount),
    ).toEqual([514, undefined]);
  });

  it("reads a tab's colour, hidden flag and frozen counts, defaulting what Google leaves out", () => {
    const { api } = recordingSheets({
      payload: {
        sheets: [
          {
            properties: {
              sheetId: 111,
              hidden: true,
              tabColorStyle: { rgbColor: { red: 1, blue: 0.5 } },
              gridProperties: { frozenRowCount: 4, frozenColumnCount: 1 },
            },
          },
          {
            properties: {
              sheetId: 222,
              tabColorStyle: { themeColor: "ACCENT1" },
            },
          },
          { properties: { sheetId: 333 } },
        ],
      },
    });

    expect(
      api.fetchSheetProperties().sheets.map((sheet) => sheet.tabProperties),
    ).toEqual([
      {
        color: "#ff0080",
        hidden: true,
        frozenRows: 4,
        frozenColumns: 1,
      },
      {
        color: "ACCENT1",
        hidden: false,
        frozenRows: 0,
        frozenColumns: 0,
      },
      {
        color: undefined,
        hidden: false,
        frozenRows: 0,
        frozenColumns: 0,
      },
    ]);
  });

  it("reads a Table column with no columnIndex as index 0", () => {
    const { api } = recordingSheets({
      payload: {
        sheets: [
          {
            properties: { sheetId: 111, title: "Records" },
            tables: [
              {
                tableId: "tbl",
                range: {
                  startRowIndex: 3,
                  endRowIndex: 11,
                  startColumnIndex: 2,
                  endColumnIndex: 4,
                },
                columnProperties: [
                  { columnName: "Name", columnType: "TEXT" },
                  { columnIndex: 1, columnName: "Amount" },
                ],
              },
            ],
          },
        ],
      },
    });

    const columns =
      api.fetchSheetProperties().sheets[0]?.tables?.[0]?.columnProperties;
    expect(columns?.map((column) => column.columnIndex)).toEqual([0, 1]);
  });

  it("maps a boolean rule, a multi-range rule and an unmodelable rule in list order", () => {
    const pink = { red: 0.95686275, green: 0.8, blue: 0.8 };
    const { api } = recordingSheets({
      payload: {
        sheets: [
          {
            properties: { sheetId: 111, title: "Records" },
            conditionalFormats: [
              {
                ranges: [
                  {
                    sheetId: 111,
                    startRowIndex: 4,
                    endRowIndex: 11,
                    startColumnIndex: 0,
                    endColumnIndex: 5,
                  },
                ],
                booleanRule: {
                  condition: {
                    type: "CUSTOM_FORMULA",
                    values: [{ userEnteredValue: "=$A5" }],
                  },
                  format: {
                    backgroundColor: pink,
                    backgroundColorStyle: { rgbColor: pink },
                    textFormat: {
                      foregroundColor: { red: 0.4 },
                      foregroundColorStyle: { rgbColor: { red: 0.4 } },
                    },
                  },
                },
              },
              {
                ranges: [
                  {
                    sheetId: 111,
                    startRowIndex: 4,
                    endRowIndex: 6,
                    startColumnIndex: 0,
                    endColumnIndex: 1,
                  },
                  {
                    sheetId: 111,
                    startRowIndex: 4,
                    endRowIndex: 6,
                    startColumnIndex: 3,
                    endColumnIndex: 4,
                  },
                ],
                booleanRule: {
                  condition: {
                    type: "NUMBER_EQ",
                    values: [{ userEnteredValue: "1" }],
                  },
                  format: { backgroundColor: { red: 0, green: 1, blue: 0 } },
                },
              },
              {
                ranges: [
                  {
                    sheetId: 111,
                    startRowIndex: 4,
                    endRowIndex: 11,
                    startColumnIndex: 2,
                    endColumnIndex: 3,
                  },
                ],
                gradientRule: {
                  minpoint: { color: { red: 1 }, type: "MIN" },
                  maxpoint: { color: { red: 0 }, type: "MAX" },
                },
              },
            ],
          },
        ],
      },
    });

    const rules = api.fetchConditionalFormatRules()[0]?.rules;

    expect(rules).toHaveLength(3);
    expect(rules?.[0]).toEqual({
      kind: "boolean",
      ranges: [
        {
          sheetId: 111,
          startRowIndex: 4,
          endRowIndex: 11,
          startColumnIndex: 0,
          endColumnIndex: 5,
        },
      ],
      condition: { type: "CUSTOM_FORMULA", formula: "=$A5" },
      format: {
        backgroundColor: {
          red: 244 / 255,
          green: 204 / 255,
          blue: 204 / 255,
        },
        foregroundColor: { red: 102 / 255 },
      },
    });
    expect(rules?.[1]).toEqual({
      kind: "boolean",
      ranges: [
        {
          sheetId: 111,
          startRowIndex: 4,
          endRowIndex: 6,
          startColumnIndex: 0,
          endColumnIndex: 1,
        },
        {
          sheetId: 111,
          startRowIndex: 4,
          endRowIndex: 6,
          startColumnIndex: 3,
          endColumnIndex: 4,
        },
      ],
      condition: { type: "NUMBER_EQ", value: 1 },
      format: { backgroundColor: { red: 0, green: 1, blue: 0 } },
    });
    expect(rules?.[2]).toEqual({
      kind: "unmodelable",
      index: 2,
      ranges: [
        {
          sheetId: 111,
          startRowIndex: 4,
          endRowIndex: 11,
          startColumnIndex: 2,
          endColumnIndex: 3,
        },
      ],
      rawContent:
        '{"gradientRule":{"minpoint":{"color":{"red":1},"type":"MIN"},"maxpoint":{"color":{"red":0},"type":"MAX"}}}',
    });
  });
});

describe("GoogleSheetsAPI.fetchSheetProperties conditional-format rules", () => {
  const rule = {
    ranges: [{ sheetId: 111, startRowIndex: 4, endRowIndex: 6 }],
    booleanRule: {
      condition: {
        type: "NUMBER_GREATER",
        values: [{ userEnteredValue: "1" }],
      },
    },
  };
  const payload = {
    sheets: [
      { properties: { sheetId: 111 }, conditionalFormats: [rule] },
      { properties: { sheetId: 222 } },
    ],
  };

  it("reads each sheet's rules on the one get when asked, a sheet Google left the list off reading as none", () => {
    const { api, getCalls } = recordingSheets({ payload });

    const { sheets } = api.fetchSheetProperties({
      shouldIncludeConditionalFormats: true,
    });

    expect(sheets.map((sheet) => sheet.conditionalFormats)).toEqual([
      [
        {
          kind: "boolean",
          ranges: [
            {
              sheetId: 111,
              startRowIndex: 4,
              endRowIndex: 6,
              startColumnIndex: 0,
            },
          ],
          condition: { type: "NUMBER_GREATER", value: 1 },
          format: {},
        },
      ],
      [],
    ]);
    expect(getCalls).toHaveLength(1);
    expect(getCalls[0]?.fields).toContain(",conditionalFormats)");
  });

  it("leaves rules unread and unasked by default", () => {
    const { api, getCalls } = recordingSheets({ payload });

    const { sheets } = api.fetchSheetProperties();

    expect(sheets.map((sheet) => sheet.conditionalFormats)).toEqual([
      undefined,
      undefined,
    ]);
    expect(getCalls[0]?.fields).not.toContain("conditionalFormats");
  });
});

describe("GoogleSheetsAPI grid masks", () => {
  it("leaves each cell's formula out of the Apps Script host's plain grid read", () => {
    const { api, getByDataFilterFields } = recordingSheets();

    api.fetchGrid([{ sheetId: 1 }], { shouldIncludeProgrammaticFacts: false });

    expect(getByDataFilterFields[0]).toContain(
      "rowData(values(effectiveValue)))",
    );
  });
});

describe("GoogleSheetsAPI time zone read", () => {
  const timeZoneMask = "properties(timeZone)";

  it("carries the spreadsheet's time zone in the sheet-properties mask and both Apps Script grid masks", () => {
    const { api, getCalls, getByDataFilterFields } = recordingSheets();

    api.fetchSheetProperties();
    api.fetchGrid([{ sheetId: 1 }], { shouldIncludeProgrammaticFacts: false });
    api.fetchGrid([{ sheetId: 1 }], { shouldIncludeProgrammaticFacts: true });

    const masks = [getCalls[0]?.fields, ...getByDataFilterFields];
    expect(masks).toHaveLength(3);
    for (const mask of masks) {
      expect(mask?.startsWith(`${timeZoneMask},sheets(`)).toBe(true);
    }
  });

  it("asks for each sheet's row and column counts and each Table column's type in the sheet-properties mask and both Apps Script grid masks", () => {
    const { api, getCalls, getByDataFilterFields } = recordingSheets();

    api.fetchSheetProperties();
    api.fetchGrid([{ sheetId: 1 }], { shouldIncludeProgrammaticFacts: false });
    api.fetchGrid([{ sheetId: 1 }], { shouldIncludeProgrammaticFacts: true });

    const masks = [getCalls[0]?.fields, ...getByDataFilterFields];
    expect(masks).toHaveLength(3);
    for (const mask of masks) {
      expect(mask).toContain(
        "properties(sheetId,title,hidden,tabColorStyle,gridProperties(rowCount,columnCount,frozenRowCount,frozenColumnCount))",
      );
      expect(mask).toMatch(
        /tables\(tableId,name,range,columnProperties\(columnIndex,[^)]*columnType/,
      );
    }
  });

  it("maps the payload's time zone onto the snapshot", () => {
    const { api } = recordingSheets({
      payload: {
        properties: { timeZone: "Europe/Paris" },
        sheets: [],
      },
    });

    expect(api.fetchSheetProperties().timeZone).toBe("Europe/Paris");
  });

  it("maps a payload with no time zone to null", () => {
    const { api } = recordingSheets({ payload: { sheets: [] } });

    expect(api.fetchSheetProperties().timeZone).toBeNull();
  });

  it("fetches the time zone alone with a plain get masking only that field", () => {
    const { api, getCalls } = recordingSheets({
      payload: {
        properties: { timeZone: "Asia/Tokyo" },
      },
    });

    expect(api.fetchTimeZone()).toBe("Asia/Tokyo");
    expect(getCalls).toEqual([{ spreadsheetId, fields: timeZoneMask }]);
  });

  it("answers null when the lone time zone fetch comes back without it", () => {
    const { api } = recordingSheets({ payload: {} });

    expect(api.fetchTimeZone()).toBeNull();
  });
});

describe("GoogleSheetsAPI conditional format read", () => {
  it("reads rules with a plain get, never getByDataFilter", () => {
    const { api, getCalls, getByDataFilterCalls } = recordingSheets({
      payload: {
        sheets: [{ properties: { sheetId: 111 } }],
      },
    });

    api.fetchConditionalFormatRules();

    expect(getCalls).toEqual([
      {
        spreadsheetId,
        fields: "sheets(properties(sheetId),conditionalFormats)",
      },
    ]);
    expect(getByDataFilterCalls).toHaveLength(0);
  });

  it("reads omitted zero fields in a rule range as zero", () => {
    const { api } = recordingSheets({
      payload: {
        sheets: [
          {
            properties: { sheetId: 0 },
            conditionalFormats: [
              {
                ranges: [{ endRowIndex: 11, endColumnIndex: 1 }],
                gradientRule: {},
              },
            ],
          },
        ],
      },
    });

    expect(api.fetchConditionalFormatRules()[0]?.rules[0]?.ranges).toEqual([
      {
        sheetId: 0,
        startRowIndex: 0,
        endRowIndex: 11,
        startColumnIndex: 0,
        endColumnIndex: 1,
      },
    ]);
  });

  it("reads a theme colour style, or one that disagrees with its colour, as unmodelable", () => {
    const green = { red: 0, green: 1, blue: 0 };
    const rule = (format: GoogleAppsScript.Sheets.Schema.CellFormat) => ({
      ranges: [{ sheetId: 111, startRowIndex: 4 }],
      booleanRule: {
        condition: {
          type: "NUMBER_EQ",
          values: [{ userEnteredValue: "1" }],
        },
        format,
      },
    });
    const { api } = recordingSheets({
      payload: {
        sheets: [
          {
            properties: { sheetId: 111 },
            conditionalFormats: [
              rule({
                backgroundColor: green,
                backgroundColorStyle: { themeColor: "ACCENT1" },
              }),
              rule({
                backgroundColor: green,
                backgroundColorStyle: { rgbColor: { red: 1 } },
              }),
            ],
          },
        ],
      },
    });

    expect(
      api.fetchConditionalFormatRules()[0]?.rules.map((read) => read.kind),
    ).toEqual(["unmodelable", "unmodelable"]);
  });

  it("reads a NUMBER_* rule holding text as unmodelable with its raw content, and one holding any number form as boolean", () => {
    const numberRule = ({
      type,
      userEnteredValue,
    }: {
      type: string;
      userEnteredValue: string;
    }) => ({
      ranges: [{ sheetId: 111, startRowIndex: 4 }],
      booleanRule: {
        condition: { type, values: [{ userEnteredValue }] },
        format: { backgroundColor: { red: 1, green: 0, blue: 0 } },
      },
    });
    const textRule = numberRule({ type: "NUMBER_EQ", userEnteredValue: "Yes" });
    const { api } = recordingSheets({
      payload: {
        sheets: [
          {
            properties: { sheetId: 111 },
            conditionalFormats: [
              textRule,
              numberRule({ type: "NUMBER_GREATER", userEnteredValue: "FALSE" }),
              numberRule({ type: "NUMBER_EQ", userEnteredValue: "1.50" }),
              numberRule({ type: "NUMBER_LESS", userEnteredValue: "-2" }),
              numberRule({ type: "TEXT_EQ", userEnteredValue: "Yes" }),
            ],
          },
        ],
      },
    });

    const rules = api.fetchConditionalFormatRules()[0]?.rules ?? [];

    expect(rules[0]).toMatchObject({
      kind: "unmodelable",
      index: 0,
      rawContent: JSON.stringify({ ...textRule, ranges: undefined }),
    });
    expect(rules.map((read) => read.kind)).toEqual([
      "unmodelable",
      "unmodelable",
      "boolean",
      "boolean",
      "boolean",
    ]);
  });

  it("reads a sheet whose rule list Google omitted as having no rules", () => {
    const { api } = recordingSheets({
      payload: {
        sheets: [{ properties: { sheetId: 111 } }],
      },
    });

    expect(api.fetchConditionalFormatRules()).toEqual([
      { sheetGid: 111, rules: [] },
    ]);
  });
});

describe("GoogleSheetsAPI protected range read", () => {
  it("reads protections with a plain get, never getByDataFilter", () => {
    const { api, getCalls, getByDataFilterCalls } = recordingSheets({
      payload: {
        sheets: [{ properties: { sheetId: 111 } }],
      },
    });

    api.fetchEditProtections();

    expect(getCalls).toEqual([
      {
        spreadsheetId,
        fields: "sheets(properties(sheetId),protectedRanges)",
      },
    ]);
    expect(getByDataFilterCalls).toHaveLength(0);
  });

  it("reads a sheet whose protection list Google omitted as having none", () => {
    const { api } = recordingSheets({
      payload: {
        sheets: [{ properties: { sheetId: 111 } }],
      },
    });

    expect(api.fetchEditProtections()).toEqual([
      { sheetGid: 111, protections: [] },
    ]);
  });

  it("reads omitted zero fields in a protection range as zero", () => {
    const { api } = recordingSheets({
      payload: {
        sheets: [
          {
            properties: { sheetId: 0 },
            protectedRanges: [
              {
                protectedRangeId: 3,
                range: { endRowIndex: 11, endColumnIndex: 1 },
                warningOnly: true,
              },
            ],
          },
        ],
      },
    });

    expect(api.fetchEditProtections()[0]?.protections[0]).toEqual({
      kind: "warning",
      id: 3,
      range: {
        sheetId: 0,
        startRowIndex: 0,
        endRowIndex: 11,
        startColumnIndex: 0,
        endColumnIndex: 1,
      },
      description: "",
      users: [],
      groups: [],
      unprotectedRanges: [],
      requestingUserCanEdit: false,
    });
  });

  it("reads a warning's editors as none, since Google lists them but a warning ignores them", () => {
    const { api } = recordingSheets({
      payload: {
        sheets: [
          {
            properties: { sheetId: 111 },
            protectedRanges: [
              {
                protectedRangeId: 5,
                range: {
                  sheetId: 111,
                  startRowIndex: 4,
                  endRowIndex: 16,
                  startColumnIndex: 1,
                  endColumnIndex: 2,
                },
                warningOnly: true,
                editors: {
                  users: [
                    "service@example.iam.gserviceaccount.com",
                    "owner@example.com",
                  ],
                  groups: ["team@example.com"],
                },
              },
            ],
          },
        ],
      },
    });

    const protection = api.fetchEditProtections()[0]?.protections[0];
    expect(protection).toMatchObject({
      kind: "warning",
      users: [],
      groups: [],
    });
  });

  it("reads a named-range-backed protection as unmodelable and still carries its id", () => {
    const { api } = recordingSheets({
      payload: {
        sheets: [
          {
            properties: { sheetId: 111 },
            protectedRanges: [
              {
                protectedRangeId: 9,
                namedRangeId: "named-1",
                range: { sheetId: 111, startRowIndex: 4, endRowIndex: 11 },
                warningOnly: true,
              },
            ],
          },
        ],
      },
    });

    expect(api.fetchEditProtections()[0]?.protections[0]).toEqual({
      kind: "unmodelable",
      id: 9,
    });
  });

  it("reads a protection with column bounds and no row bounds as a whole-column range, not a whole sheet", () => {
    const { api } = recordingSheets({
      payload: {
        sheets: [
          {
            properties: { sheetId: 111 },
            protectedRanges: [
              {
                protectedRangeId: 8,
                range: {
                  sheetId: 111,
                  startColumnIndex: 4,
                  endColumnIndex: 5,
                },
                warningOnly: true,
              },
            ],
          },
        ],
      },
    });

    expect(api.fetchEditProtections()[0]?.protections[0]).toEqual({
      kind: "warning",
      id: 8,
      range: {
        sheetId: 111,
        startRowIndex: 0,
        startColumnIndex: 4,
        endColumnIndex: 5,
      },
      description: "",
      users: [],
      groups: [],
      unprotectedRanges: [],
      requestingUserCanEdit: false,
    });
  });
});

describe("GoogleSheetsAPI protected range write", () => {
  it("maps a lock with named editors and a whole-sheet warning with unprotected ranges", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([
      {
        kind: "addProtectedRange",
        protection: {
          kind: "lock",
          range: {
            sheetId: 111,
            startRowIndex: SheetIndex.row(4),
            endRowIndex: SheetIndex.row(5),
            startColumnIndex: SheetIndex.col(0),
            endColumnIndex: SheetIndex.col(1),
          },
          description: "cell lock",
          users: ["editor@example.com"],
          groups: ["group@example.com"],
          unprotectedRanges: [],
        },
      },
      {
        kind: "addProtectedRange",
        protection: {
          kind: "warning",
          range: { sheetId: 111 },
          description: "sheet warning",
          users: [],
          groups: [],
          unprotectedRanges: [
            {
              sheetId: 111,
              startRowIndex: SheetIndex.row(4),
              endRowIndex: SheetIndex.row(5),
              startColumnIndex: SheetIndex.col(1),
              endColumnIndex: SheetIndex.col(2),
            },
          ],
        },
      },
    ]);

    expect(batchUpdateCalls[0]?.requests).toEqual([
      {
        addProtectedRange: {
          protectedRange: {
            range: {
              sheetId: 111,
              startRowIndex: 4,
              endRowIndex: 5,
              startColumnIndex: 0,
              endColumnIndex: 1,
            },
            description: "cell lock",
            editors: {
              users: ["editor@example.com"],
              groups: ["group@example.com"],
            },
          },
        },
      },
      {
        addProtectedRange: {
          protectedRange: {
            range: { sheetId: 111 },
            description: "sheet warning",
            warningOnly: true,
            unprotectedRanges: [
              {
                sheetId: 111,
                startRowIndex: 4,
                endRowIndex: 5,
                startColumnIndex: 1,
                endColumnIndex: 2,
              },
            ],
          },
        },
      },
    ]);
  });

  it("writes a whole-column range as column bounds with no end row", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([
      {
        kind: "addProtectedRange",
        protection: {
          kind: "warning",
          range: {
            sheetId: 111,
            startRowIndex: SheetIndex.row(0),
            startColumnIndex: SheetIndex.col(4),
            endColumnIndex: SheetIndex.col(5),
          },
          description: "column warning",
          users: [],
          groups: [],
          unprotectedRanges: [],
        },
      },
    ]);

    expect(batchUpdateCalls[0]?.requests).toEqual([
      {
        addProtectedRange: {
          protectedRange: {
            range: {
              sheetId: 111,
              startRowIndex: 0,
              startColumnIndex: 4,
              endColumnIndex: 5,
            },
            description: "column warning",
            warningOnly: true,
          },
        },
      },
    ]);
  });

  it("reads the new protected range id from the add reply", () => {
    const { api } = recordingSheets({
      payload: { sheets: [] },
      batchUpdateResponse: () => ({
        replies: [
          {
            addProtectedRange: {
              protectedRange: { protectedRangeId: 42 },
            },
          },
        ],
      }),
    });

    expect(() =>
      api.flush([
        {
          kind: "addProtectedRange",
          protection: {
            kind: "warning",
            range: { sheetId: 111 },
            description: "",
            users: [],
            groups: [],
            unprotectedRanges: [],
          },
        },
      ]),
    ).not.toThrow();
  });

  it("throws when an add reply omits the id", () => {
    const { api } = recordingSheets({
      payload: { sheets: [] },
      batchUpdateResponse: () => ({
        replies: [{ addProtectedRange: { protectedRange: {} } }],
      }),
    });

    expect(() =>
      api.flush([
        {
          kind: "addProtectedRange",
          protection: {
            kind: "warning",
            range: { sheetId: 111 },
            description: "",
            users: [],
            groups: [],
            unprotectedRanges: [],
          },
        },
      ]),
    ).toThrowError(/protectedRangeId/);
  });
});

describe("GoogleSheetsAPI colour mapping", () => {
  it("maps the RGB record onto Google Color on the way out", () => {
    const { api, batchUpdateCalls } = recordingSheets();

    api.flush([
      {
        kind: "fillCell",
        sheetId: 1,
        rowIndex: SheetIndex.row(0),
        colIndex: SheetIndex.col(0),
        backgroundColor: lightGreen,
      },
    ]);

    expect(
      batchUpdateCalls[0]?.requests?.[0]?.updateCells?.rows?.[0]?.values?.[0]
        ?.userEnteredFormat?.backgroundColor,
    ).toEqual(lightGreen);
  });

  it("maps Google Color back to the RGB record", () => {
    const { api } = recordingSheets({
      payload: {
        sheets: [
          {
            properties: { sheetId: 1, title: "Records" },
            data: [
              {
                startColumn: 0,
                startRow: 0,
                columnMetadata: [{}],
                rowData: [
                  {
                    values: [
                      {
                        effectiveValue: { stringValue: "x" },
                        userEnteredFormat: { backgroundColor: lightGreen },
                      },
                    ],
                  },
                ],
              },
            ],
          },
        ],
      },
    });

    expect(
      api.fetchSheetProperties().sheets[0]?.gridBlocks?.[0]?.rows[0]?.cells[0]
        ?.backgroundColor,
    ).toEqual(lightGreen);
  });
});

describe("GoogleSheetsAPI HTTP transport", () => {
  function seedApi(props: { isDryRun?: boolean } = {}) {
    const transport = vi.fn((_request: SheetsHttpRequest) => ({
      spreadsheetId,
      sheets: [],
    }));
    const reported: GoogleRequest[] = [];
    const reads: SheetsHttpRead[] = [];
    const api = GoogleSheetsAPI.initHttp({
      spreadsheetId,
      transport,
      reportRead: (read) => reads.push(read),
      gateFlush: (requests, send) => {
        reported.push(...requests);
        return props.isDryRun ? {} : send(requests);
      },
    });
    return { api, transport, reported, reads };
  }

  it("reports each read with the grid ranges it asked for, none for a plain get", () => {
    const { api, reads } = seedApi();
    const gridRange = { sheetId: 111, startRowIndex: 0, endRowIndex: 4 };

    api.fetchSheetProperties();
    api.fetchGrid([gridRange], { shouldIncludeProgrammaticFacts: false });

    expect(reads).toEqual([
      { gridRanges: [], spreadsheet: { spreadsheetId, sheets: [] } },
      { gridRanges: [gridRange], spreadsheet: { spreadsheetId, sheets: [] } },
    ]);
  });

  it("sends one GET for sheet properties, carrying the field mask", () => {
    const { api, transport } = seedApi();
    const fields =
      "properties(timeZone),sheets(properties(sheetId,title,hidden,tabColorStyle,gridProperties(rowCount,columnCount,frozenRowCount,frozenColumnCount)),tables(tableId,name,range,columnProperties(columnIndex,columnType)))";

    api.fetchSheetProperties();

    // eslint-disable-next-line style/no-call-assertion -- the call is the contract: this file alone tests the request the adapter puts on the wire.
    expect(transport).toHaveBeenCalledWith({
      method: "GET",
      url:
        `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}` +
        `?fields=${encodeURIComponent(fields)}`,
      body: null,
    });
  });

  it("posts grid ranges as a getByDataFilter body", () => {
    const { api, transport } = seedApi();
    const gridRanges = [{ sheetId: 111, startRowIndex: 0 }];

    api.fetchGrid(gridRanges, {
      shouldIncludeProgrammaticFacts: false,
    });

    expect(transport.mock.calls[0]?.[0].method).toBe("POST");
    expect(transport.mock.calls[0]?.[0].url).toContain(":getByDataFilter");
    expect(JSON.parse(transport.mock.calls[0]?.[0].body ?? "")).toEqual({
      dataFilters: [{ gridRange: gridRanges[0] }],
      includeGridData: true,
    });
  });

  it("posts mapped writes to batchUpdate when the run is not a dry run", () => {
    const { api, transport } = seedApi();

    api.flush([
      {
        kind: "fillCell",
        sheetId: 111,
        rowIndex: SheetIndex.row(5),
        colIndex: SheetIndex.col(2),
        value: "x",
      },
    ]);

    expect(transport.mock.calls[0]?.[0].url).toContain(":batchUpdate");
    expect(
      JSON.parse(transport.mock.calls[0]?.[0].body ?? "").requests,
    ).toHaveLength(1);
  });

  it("sends nothing at all on a dry run, and reports what it withheld", () => {
    const { api, transport, reported } = seedApi({ isDryRun: true });

    api.flush([
      {
        kind: "fillCell",
        sheetId: 111,
        rowIndex: SheetIndex.row(5),
        colIndex: SheetIndex.col(2),
        value: "x",
      },
    ]);

    // eslint-disable-next-line style/no-call-assertion -- the count is the contract: a dry run puts nothing on the wire.
    expect(transport).not.toHaveBeenCalled();
    expect(reported).toHaveLength(1);
    expect(reported[0]?.updateCells).toBeDefined();
  });

  it("still reads from the live spreadsheet on a dry run", () => {
    const { api, transport } = seedApi({ isDryRun: true });

    api.fetchSheetProperties();
    api.fetchGrid([{ sheetId: 111, startRowIndex: SheetIndex.row(0) }], {
      shouldIncludeProgrammaticFacts: false,
    });

    // eslint-disable-next-line style/no-call-assertion -- the count is the contract: each read is a round trip to the rate-limited API.
    expect(transport).toHaveBeenCalledTimes(2);
  });
});

describe("GoogleSheetsAPI spreadsheet binding", () => {
  it("sends its bound spreadsheet id to get, getByDataFilter and batchUpdate", () => {
    const { api, requestedIds } = recordingSheets();

    api.fetchSheetProperties();
    api.fetchGrid([{ sheetId: 111, startRowIndex: SheetIndex.row(0) }], {
      shouldIncludeProgrammaticFacts: false,
    });
    api.flush([
      {
        kind: "fillCell",
        sheetId: 111,
        rowIndex: SheetIndex.row(5),
        colIndex: SheetIndex.col(2),
        value: "x",
      },
    ]);

    expect(requestedIds).toEqual([spreadsheetId, spreadsheetId, spreadsheetId]);
  });

  it("asks for a bound script when Apps Script has no active spreadsheet", () => {
    stubScriptAndSpreadsheetApp({ spreadsheetId: null });
    vi.stubGlobal("Sheets", { Spreadsheets: {} });

    expect(() => GoogleSheetsAPI.forAppsScript("ask")).toThrowError(
      "bind the Apps Script project to its spreadsheet",
    );
    vi.unstubAllGlobals();
  });
});

describe("GoogleSheetsAPI raw request", () => {
  it("sends a wrapped raw request out of flush unchanged", () => {
    const { api, batchUpdateCalls } = recordingSheets();
    const request: GoogleRequest = {
      updateDimensionProperties: {
        range: {
          sheetId: 111,
          dimension: "COLUMNS",
          startIndex: 0,
          endIndex: 1,
        },
        properties: { pixelSize: 40 },
        fields: "pixelSize",
      },
    };

    api.flush([{ kind: "raw", request: googleRawRequest(request) }]);

    expect(batchUpdateCalls).toEqual([{ requests: [request] }]);
  });

  it("will not take a Google request that was not wrapped", () => {
    const request: GoogleRequest = { updateTable: { table: { tableId: "t" } } };

    // @ts-expect-error A raw write takes only the port's opaque type.
    const operation: LocalWriteOperation = { kind: "raw", request };

    expect(operation.kind).toBe("raw");
  });
});

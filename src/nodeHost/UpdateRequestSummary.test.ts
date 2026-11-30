import { describe, expect, it } from "vitest";

import type { GoogleRequest } from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import { getTableTraitByName } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { UpdateRequestSummary } from "./UpdateRequestSummary.ts";

const itemGid = getTableTraitByName("item", "sheetGid");
const unknownGid = 999999;

function onlyLine(request: GoogleRequest): string {
  const [line] = UpdateRequestSummary.init([request]).lines;
  return (line ?? "").replace(/\s+/g, " ").trim();
}

describe("UpdateRequestSummary.lines", () => {
  it("names the sheet, the range, the values and the field mask of a cell write", () => {
    expect(
      onlyLine({
        updateCells: {
          range: {
            sheetId: itemGid,
            startRowIndex: 4,
            endRowIndex: 6,
            startColumnIndex: 2,
            endColumnIndex: 3,
          },
          rows: [
            { values: [{ userEnteredValue: { stringValue: "yes" } }] },
            { values: [{ userEnteredValue: { numberValue: 42 } }] },
          ],
          fields: "userEnteredValue",
        },
      }),
    ).toBe('updateCells item!C5:C6 2 cell(s) "yes", 42 [userEnteredValue]');
  });

  it("falls back to the gid for a sheet the config does not describe", () => {
    expect(
      onlyLine({
        updateCells: {
          range: { sheetId: unknownGid, startRowIndex: 0, endRowIndex: 1 },
        },
      }),
    ).toContain(`gid ${unknownGid}`);
  });

  it("falls back to the gid for a sheet holding several managed Tables, since no one Table names it", () => {
    const layoutGid = getTableTraitByName("layoutLeft", "sheetGid");
    expect(
      onlyLine({
        updateCells: {
          range: { sheetId: layoutGid, startRowIndex: 0, endRowIndex: 1 },
        },
      }),
    ).toContain(`gid ${layoutGid}!`);
  });

  it("counts every cell a column fill covers", () => {
    expect(
      onlyLine({
        repeatCell: {
          range: {
            sheetId: itemGid,
            startRowIndex: 4,
            endRowIndex: 9,
            startColumnIndex: 5,
            endColumnIndex: 6,
          },
          cell: { userEnteredValue: { boolValue: false } },
          fields: "userEnteredValue",
        },
      }),
    ).toBe("repeatCell item!F5:F9 5 cell(s) false [userEnteredValue]");
  });

  it("names the range, cell count and condition type of a data-validation rule", () => {
    expect(
      onlyLine({
        setDataValidation: {
          range: {
            sheetId: itemGid,
            startRowIndex: 4,
            endRowIndex: 5,
            startColumnIndex: 5,
            endColumnIndex: 6,
          },
          rule: { condition: { type: "BOOLEAN" } },
        },
      }),
    ).toBe("setDataValidation item!F5:F5 1 cell(s) BOOLEAN");
  });

  it("counts the rows an append adds", () => {
    expect(
      onlyLine({
        appendCells: {
          sheetId: itemGid,
          rows: [{ values: [{ userEnteredValue: { stringValue: "r:abc" } }] }],
          fields: "userEnteredValue",
        },
      }),
    ).toBe('appendCells item 1 row(s) "r:abc" [userEnteredValue]');
  });

  it("states a row delete as the 1-based rows it removes", () => {
    expect(
      onlyLine({
        deleteDimension: {
          range: {
            sheetId: itemGid,
            dimension: "ROWS",
            startIndex: 6,
            endIndex: 9,
          },
        },
      }),
    ).toBe("deleteDimension item!7:9 delete 3 rows");
  });

  it("states a column insert by its column letter", () => {
    expect(
      onlyLine({
        insertDimension: {
          range: {
            sheetId: itemGid,
            dimension: "COLUMNS",
            startIndex: 27,
            endIndex: 28,
          },
        },
      }),
    ).toBe("insertDimension item!AB:AB insert 1 columns");
  });

  it("states grid growth as the rows it adds past the edge", () => {
    expect(
      onlyLine({
        appendDimension: { sheetId: itemGid, dimension: "ROWS", length: 3 },
      }),
    ).toBe("appendDimension item append 3 rows");
  });

  it("states a bounded insert and delete as their range and the rows or columns they shift", () => {
    const range = {
      sheetId: itemGid,
      startRowIndex: 6,
      endRowIndex: 8,
      startColumnIndex: 0,
      endColumnIndex: 3,
    };

    expect([
      onlyLine({ insertRange: { range, shiftDimension: "ROWS" } }),
      onlyLine({ deleteRange: { range, shiftDimension: "COLUMNS" } }),
    ]).toEqual([
      "insertRange item!A7:C8 insert 2 rows",
      "deleteRange item!A7:C8 delete 3 columns",
    ]);
  });

  it("names a copy's destination, cell count, source and paste type", () => {
    expect(
      onlyLine({
        copyPaste: {
          source: {
            sheetId: itemGid,
            startRowIndex: 5,
            endRowIndex: 6,
            startColumnIndex: 0,
            endColumnIndex: 3,
          },
          destination: {
            sheetId: itemGid,
            startRowIndex: 6,
            endRowIndex: 8,
            startColumnIndex: 0,
            endColumnIndex: 3,
          },
          pasteType: "PASTE_FORMAT",
          pasteOrientation: "NORMAL",
        },
      }),
    ).toBe("copyPaste item!A7:C8 6 cell(s) from item!A6:C6 PASTE_FORMAT");
  });

  it("names a cut's source, cell count, destination cell and paste type", () => {
    expect(
      onlyLine({
        cutPaste: {
          source: {
            sheetId: itemGid,
            startRowIndex: 5,
            endRowIndex: 7,
            startColumnIndex: 3,
            endColumnIndex: 5,
          },
          destination: { sheetId: itemGid, rowIndex: 5, columnIndex: 1 },
          pasteType: "PASTE_NORMAL",
        },
      }),
    ).toBe("cutPaste item!D6:E7 4 cell(s) to item!B6 PASTE_NORMAL");
  });

  it("states a sort by its column and direction", () => {
    expect(
      onlyLine({
        sortRange: {
          range: { sheetId: itemGid, startRowIndex: 4 },
          sortSpecs: [{ dimensionIndex: 2, sortOrder: "ASCENDING" }],
        },
      }),
    ).toBe("sortRange item!A5: by column C ascending");
  });

  it("states a range-scoped replace as its range, its two strings and its flags", () => {
    expect(
      onlyLine({
        findReplace: {
          find: "Old",
          replacement: "New",
          matchEntireCell: true,
          range: {
            sheetId: itemGid,
            startRowIndex: 4,
            endRowIndex: 9,
            startColumnIndex: 2,
            endColumnIndex: 3,
          },
        },
      }),
    ).toBe(
      'findReplace item!C5:C9 matching cells "Old" → "New" matchEntireCell',
    );
  });

  it("names the whole sheet when the replace is scoped by sheet rather than range", () => {
    expect(
      onlyLine({
        findReplace: {
          find: "Old",
          replacement: "New",
          sheetId: itemGid,
        },
      }),
    ).toBe('findReplace item!all matching cells "Old" → "New" (no flags)');
  });

  it("says every sheet when the replace is unscoped", () => {
    expect(
      onlyLine({
        findReplace: {
          find: "Old",
          replacement: "New",
          allSheets: true,
          includeFormulas: true,
        },
      }),
    ).toBe(
      'findReplace every sheet matching cells "Old" → "New" includeFormulas',
    );
  });

  it("names the sheet, coordinate, formula text and PASTE_FORMULA of a formula paste", () => {
    expect(
      onlyLine({
        pasteData: {
          coordinate: {
            sheetId: itemGid,
            rowIndex: 4,
            columnIndex: 6,
          },
          data: '"=2+SINGLE(item[Required count])"',
          delimiter: "\t",
          type: "PASTE_FORMULA",
        },
      }),
    ).toBe(
      "pasteData item!G5:G5 1 row(s) =2+SINGLE(item[Required count]) PASTE_FORMULA",
    );
  });

  it("spans the quoted records of a column formula fill", () => {
    expect(
      onlyLine({
        pasteData: {
          coordinate: {
            sheetId: itemGid,
            rowIndex: 4,
            columnIndex: 6,
          },
          data: '"=2+1"\n"=2+1"\n"=2+1"',
          delimiter: "\t",
          type: "PASTE_FORMULA",
        },
      }),
    ).toBe("pasteData item!G5:G7 3 row(s) =2+1 PASTE_FORMULA");
  });

  it("names the sheet, range and condition of an added conditional format rule", () => {
    expect(
      onlyLine({
        addConditionalFormatRule: {
          index: 0,
          rule: {
            ranges: [
              {
                sheetId: itemGid,
                startRowIndex: 4,
                endRowIndex: 11,
                startColumnIndex: 0,
                endColumnIndex: 1,
              },
            ],
            booleanRule: {
              condition: { type: "CUSTOM_FORMULA" },
            },
          },
        },
      }),
    ).toBe("addConditionalFormatRule item!A5:A11 prepend CUSTOM_FORMULA");
  });

  it("names the range, index and condition of an updated conditional format rule", () => {
    expect(
      onlyLine({
        updateConditionalFormatRule: {
          sheetId: itemGid,
          index: 2,
          rule: {
            ranges: [
              {
                sheetId: itemGid,
                startRowIndex: 4,
                endRowIndex: 11,
                startColumnIndex: 0,
                endColumnIndex: 1,
              },
            ],
            booleanRule: {
              condition: { type: "CUSTOM_FORMULA" },
            },
          },
        },
      }),
    ).toBe("updateConditionalFormatRule item!A5:A11 index 2 CUSTOM_FORMULA");
  });

  it("names the sheet and index of a deleted conditional format rule", () => {
    expect(
      onlyLine({
        deleteConditionalFormatRule: {
          sheetId: itemGid,
          index: 3,
        },
      }),
    ).toBe("deleteConditionalFormatRule item index 3");
  });

  it("names the range and kind of an added protected range", () => {
    expect(
      onlyLine({
        addProtectedRange: {
          protectedRange: {
            range: {
              sheetId: itemGid,
              startRowIndex: 4,
              endRowIndex: 11,
              startColumnIndex: 0,
              endColumnIndex: 1,
            },
            warningOnly: true,
            description: "id warning",
          },
        },
      }),
    ).toBe("addProtectedRange item!A5:A11 warning id warning");
  });

  it("names the id of a deleted protected range", () => {
    expect(
      onlyLine({
        deleteProtectedRange: { protectedRangeId: 11 },
      }),
    ).toBe("deleteProtectedRange (no sheet) id 11");
  });

  it("states a Table widen as the range it now covers", () => {
    expect(
      onlyLine({
        updateTable: {
          table: {
            tableId: "t1",
            range: {
              sheetId: itemGid,
              startRowIndex: 3,
              endRowIndex: 8,
              startColumnIndex: 0,
              endColumnIndex: 3,
            },
          },
          fields: "range",
        },
      }),
    ).toBe("updateTable t1 range item!A4:C8 [range]");
  });

  it("lists every column of a table column properties update in index order as Name: TYPE", () => {
    expect(
      onlyLine({
        updateTable: {
          table: {
            tableId: "t1",
            columnProperties: [
              { columnIndex: 1, columnName: "ID" },
              { columnName: "Name", columnType: "TEXT" },
            ],
          },
          fields: "columnProperties",
        },
      }),
    ).toBe("updateTable t1 2 cols Name: TEXT, ID: — [columnProperties]");
  });

  it("names a Table rename", () => {
    expect(
      onlyLine({
        updateTable: {
          table: { tableId: "t1", name: "spreadsheetConfig" },
          fields: "name",
        },
      }),
    ).toBe("updateTable t1 name spreadsheetConfig [name]");
  });

  it("names a tab title restore", () => {
    expect(
      onlyLine({
        updateSheetProperties: {
          properties: {
            sheetId: itemGid,
            title: "Spreadsheet Config",
          },
          fields: "title",
        },
      }),
    ).toBe("updateSheetProperties item title Spreadsheet Config [title]");
  });

  it("names the GID as a number, the title and the grid size of an added tab", () => {
    expect(
      onlyLine({
        addSheet: {
          properties: {
            sheetId: itemGid,
            title: "Spreadsheet Config",
            gridProperties: { rowCount: 20, columnCount: 6 },
          },
        },
      }),
    ).toBe(
      `addSheet gid ${itemGid} add tab Spreadsheet Config (20 rows × 6 cols)`,
    );
  });

  it("names the GID as a number, the range, the name and every column of an added Table", () => {
    expect(
      onlyLine({
        addTable: {
          table: {
            name: "spreadsheetConfig",
            range: {
              sheetId: itemGid,
              startRowIndex: 2,
              endRowIndex: 5,
              startColumnIndex: 1,
              endColumnIndex: 3,
            },
            columnProperties: [
              { columnIndex: 2, columnName: "Amount", columnType: "CURRENCY" },
              { columnIndex: 1, columnName: "Name", columnType: "TEXT" },
            ],
          },
        },
      }),
    ).toBe(
      `addTable gid ${itemGid}!B3:C5 add 2 cols spreadsheetConfig (Name: TEXT, Amount: CURRENCY)`,
    );
  });

  it("names the tableId of a deleted Table", () => {
    expect(onlyLine({ deleteTable: { tableId: "tbl-0a1b2c3d4e" } })).toBe(
      "deleteTable tbl-0a1b2c3d4e delete Table",
    );
  });

  it("names the tab a deleteSheet deletes", () => {
    expect(onlyLine({ deleteSheet: { sheetId: unknownGid } })).toBe(
      `deleteSheet gid ${unknownGid} delete tab`,
    );
  });

  it("states a column hide by its column letter", () => {
    expect(
      onlyLine({
        updateDimensionProperties: {
          range: {
            sheetId: itemGid,
            dimension: "COLUMNS",
            startIndex: 1,
            endIndex: 2,
          },
          properties: { hiddenByUser: true },
          fields: "hiddenByUser",
        },
      }),
    ).toBe("updateDimensionProperties item!B:B hide 1 columns [hiddenByUser]");
  });

  it.each([
    ["an unhide", { hiddenByUser: false }, "hiddenByUser", "unhide"],
    ["a resize", { pixelSize: 40 }, "pixelSize", "update"],
  ])("states %s as no hide", (_, properties, fields, verb) => {
    expect(
      onlyLine({
        updateDimensionProperties: {
          range: {
            sheetId: itemGid,
            dimension: "ROWS",
            startIndex: 6,
            endIndex: 9,
          },
          properties,
          fields,
        },
      }),
    ).toBe(`updateDimensionProperties item!7:9 ${verb} 3 rows [${fields}]`);
  });

  it("renders a request the framework does not model as its own verb and JSON", () => {
    const line = onlyLine({
      duplicateSheet: { sourceSheetId: unknownGid },
    });

    expect(line).toContain("duplicateSheet");
    expect(line).toContain(`"sourceSheetId":${unknownGid}`);
  });

  it("is empty when nothing was queued", () => {
    const summary = UpdateRequestSummary.init([]);

    expect(summary.isEmpty).toBe(true);
    expect(summary.lines).toEqual([]);
  });
});

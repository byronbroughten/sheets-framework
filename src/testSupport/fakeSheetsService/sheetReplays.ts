import { type FakeSpreadsheet, fakeSpreadsheet } from "./fakeSpreadsheet.ts";
import { fieldMasks } from "./fieldMasks.ts";

type Response = GoogleAppsScript.Sheets.Schema.Response;

// Google's size for a tab added with no grid properties.
const defaultGrid = { rowCount: 1000, columnCount: 26 } as const;

export const sheetReplays = {
  addSheet(
    spreadsheet: FakeSpreadsheet,
    request: GoogleAppsScript.Sheets.Schema.AddSheetRequest,
  ): Response {
    const properties = request.properties ?? {};
    const sheetId =
      properties.sheetId ??
      Math.max(0, ...spreadsheet.sheets.map((sheet) => sheet.sheetId)) + 1;
    const title = properties.title ?? `Sheet${spreadsheet.sheets.length + 1}`;
    for (const sheet of spreadsheet.sheets) {
      if (sheet.sheetId === sheetId || sheet.title === title) {
        throw new Error(
          `addSheet: a sheet with gid ${sheetId} or title "${title}" already exists.`,
        );
      }
    }
    const rowCount =
      properties.gridProperties?.rowCount ?? defaultGrid.rowCount;
    const columnCount =
      properties.gridProperties?.columnCount ?? defaultGrid.columnCount;
    spreadsheet.sheets.splice(
      properties.index ?? spreadsheet.sheets.length,
      0,
      {
        sheetId,
        title,
        rows: [],
        tables: [],
        rowCount,
        columnCount,
        hiddenRowIndexes: [],
        hiddenColumnIndexes: [],
      },
    );
    return {
      addSheet: {
        properties: {
          sheetId,
          title,
          gridProperties: { rowCount, columnCount },
        },
      },
    };
  },
  deleteSheet(
    spreadsheet: FakeSpreadsheet,
    request: GoogleAppsScript.Sheets.Schema.DeleteSheetRequest,
  ): Response {
    const sheet = fakeSpreadsheet.sheet(spreadsheet, request.sheetId);
    spreadsheet.sheets.splice(spreadsheet.sheets.indexOf(sheet), 1);
    return {};
  },
  updateSheetProperties(
    spreadsheet: FakeSpreadsheet,
    request: GoogleAppsScript.Sheets.Schema.UpdateSheetPropertiesRequest,
  ): Response {
    const properties = request.properties ?? {};
    const sheet = fakeSpreadsheet.sheet(spreadsheet, properties.sheetId);
    fieldMasks.replay({
      fieldMask: request.fields,
      requestKind: "updateSheetProperties",
      fieldReplays: {
        title() {
          sheet.title = properties.title ?? "";
        },
        "gridProperties.rowCount"() {
          sheet.rowCount =
            properties.gridProperties?.rowCount ?? sheet.rowCount;
        },
        "gridProperties.columnCount"() {
          sheet.columnCount =
            properties.gridProperties?.columnCount ?? sheet.columnCount;
        },
        // From Google's updateSheetProperties reference; #256's live run records the dev sheet's answer.
        tabColorStyle() {
          sheet.tabColorStyle = properties.tabColorStyle;
        },
        hidden() {
          sheet.hidden = properties.hidden ?? false;
        },
        "gridProperties.frozenRowCount"() {
          sheet.frozenRowCount = properties.gridProperties?.frozenRowCount ?? 0;
        },
        "gridProperties.frozenColumnCount"() {
          sheet.frozenColumnCount =
            properties.gridProperties?.frozenColumnCount ?? 0;
        },
        // Counted before the move: S1 goes ahead of S2 at index 2, not 1.
        index() {
          const from = spreadsheet.sheets.indexOf(sheet);
          const to = properties.index ?? from;
          spreadsheet.sheets.splice(from, 1);
          spreadsheet.sheets.splice(to > from ? to - 1 : to, 0, sheet);
        },
      },
    });
    return {};
  },
};

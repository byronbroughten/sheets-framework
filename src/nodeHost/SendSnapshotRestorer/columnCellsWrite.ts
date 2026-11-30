import type { SheetValue } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type {
  GoogleCellData,
  GridCell,
} from "../FlushClassifier/flushClassifierTypes.ts";

type GoogleRequest = GoogleAppsScript.Sheets.Schema.Request;

// One column's values written down from its top cell.
export function columnCellsWrite(
  { sheetGid, rowIndex, colIndex }: GridCell,
  values: SheetValue[],
): GoogleRequest {
  return {
    updateCells: {
      range: {
        sheetId: sheetGid,
        startRowIndex: rowIndex,
        endRowIndex: rowIndex + values.length,
        startColumnIndex: colIndex,
        endColumnIndex: colIndex + 1,
      },
      rows: values.map((value) => ({ values: [enteredCell(value)] })),
      fields: "userEnteredValue",
    },
  };
}

// A value as values:batchGet gave it under FORMULA, entered again; a blank clears the cell.
function enteredCell(value: SheetValue): GoogleCellData {
  if (value === "") return {};
  if (typeof value === "number") {
    return { userEnteredValue: { numberValue: value } };
  }
  if (typeof value === "boolean") {
    return { userEnteredValue: { boolValue: value } };
  }
  if (value.startsWith("=")) {
    return { userEnteredValue: { formulaValue: value } };
  }
  return { userEnteredValue: { stringValue: value } };
}

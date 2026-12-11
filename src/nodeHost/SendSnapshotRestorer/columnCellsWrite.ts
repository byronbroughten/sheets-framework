import type { GoogleRequest } from "../../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type { SheetValue } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type {
  GoogleCellData,
  GridCell,
} from "../FlushClassifier/flushClassifierTypes.ts";
import { columnUpdateCells } from "./columnUpdateCells.ts";

// One column's values written down from its top cell.
export function columnCellsWrite(
  topCell: GridCell,
  values: SheetValue[],
): GoogleRequest {
  return columnUpdateCells({
    topCell,
    cells: values.map(enteredCell),
    fields: "userEnteredValue",
  });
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

import type { GoogleRequest } from "../../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type { EnteredNumberFormat } from "../../00_Source/RawSource/RawSource.ts";
import type { GridCell } from "../FlushClassifier/flushClassifierTypes.ts";
import { columnUpdateCells } from "./columnUpdateCells.ts";

// One cell's entered number format; null clears it.
export function columnNumberFormatWrite(
  cell: GridCell,
  numberFormat: EnteredNumberFormat | null,
): GoogleRequest {
  return columnUpdateCells({
    topCell: cell,
    cells: [
      numberFormat === null ? {} : { userEnteredFormat: { numberFormat } },
    ],
    fields: "userEnteredFormat.numberFormat",
  });
}

import type { SnapshotNumberFormat } from "../../01_SpreadsheetSchema/snapshotTraits.ts";
import type { GridCell } from "../FlushClassifier/flushClassifierTypes.ts";

type GoogleRequest = GoogleAppsScript.Sheets.Schema.Request;

// One cell's entered number format; null clears it.
export function columnNumberFormatWrite(
  { sheetGid, rowIndex, colIndex }: GridCell,
  numberFormat: SnapshotNumberFormat | null,
): GoogleRequest {
  return {
    updateCells: {
      range: {
        sheetId: sheetGid,
        startRowIndex: rowIndex,
        endRowIndex: rowIndex + 1,
        startColumnIndex: colIndex,
        endColumnIndex: colIndex + 1,
      },
      rows: [
        {
          values: [
            numberFormat === null
              ? {}
              : { userEnteredFormat: { numberFormat } },
          ],
        },
      ],
      fields: "userEnteredFormat.numberFormat",
    },
  };
}

import type { GoogleRequest } from "../../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type {
  GoogleCellData,
  GridCell,
} from "../FlushClassifier/flushClassifierTypes.ts";

// One column's cells written down from its top cell, only the facts the fields mask names.
export function columnUpdateCells({
  topCell,
  cells,
  fields,
}: {
  topCell: GridCell;
  cells: GoogleCellData[];
  fields: string;
}): GoogleRequest {
  const { sheetGid, rowIndex, colIndex } = topCell;
  return {
    updateCells: {
      range: {
        sheetId: sheetGid,
        startRowIndex: rowIndex,
        endRowIndex: rowIndex + cells.length,
        startColumnIndex: colIndex,
        endColumnIndex: colIndex + 1,
      },
      rows: cells.map((cell) => ({ values: [cell] })),
      fields,
    },
  };
}

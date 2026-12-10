import type {
  FakeCell,
  FakeCellValue,
  FakeRichCellValue,
} from "../fakeSheetsService.ts";
import { fakeCells } from "./fakeCells.ts";
import type { FakeSheetState } from "./fakeSpreadsheet.ts";

type GoogleCellData = GoogleAppsScript.Sheets.Schema.CellData;
type GoogleSheetData = GoogleAppsScript.Sheets.Schema.Sheet["data"];

// A fixture sheet's rows as a grid read's data blocks, shaped by the read's field mask.
export class FakeGridPayload {
  private isFormulaOnlyMask: boolean;
  private masksEnteredNumberFormat: boolean;

  constructor(fields: string | undefined) {
    this.isFormulaOnlyMask =
      fields?.includes("userEnteredValue(formulaValue)") ?? false;
    this.masksEnteredNumberFormat =
      fields?.includes("userEnteredFormat(numberFormat)") ?? false;
  }

  sheetData({
    rows,
    rowsWithNoGridData = [],
    rowsWithNoGridBlock = [],
  }: FakeSheetState): GoogleSheetData | undefined {
    if (rows.length === 0) {
      return undefined;
    }
    const columnCount = Math.max(0, ...rows.map((row) => row.length));
    const noGridDataRows = new Set(rowsWithNoGridData);
    const noGridBlockRows = new Set(rowsWithNoGridBlock);

    // Real rowData blocks run contiguously from a real startRow, so either
    // kind of absent row ends the block it was in.
    const blocks: NonNullable<GoogleSheetData> = [];
    let currentBlockRows: GoogleAppsScript.Sheets.Schema.RowData[] = [];
    let currentBlockStart: number | null = null;
    function columnMetadata(): GoogleAppsScript.Sheets.Schema.DimensionProperties[] {
      return Array.from({ length: columnCount }, () => ({}));
    }
    function flushCurrentBlock(): void {
      if (currentBlockStart !== null) {
        blocks.push({
          startColumn: 0,
          startRow: currentBlockStart,
          columnMetadata: columnMetadata(),
          rowData: currentBlockRows,
        });
      }
      currentBlockRows = [];
      currentBlockStart = null;
    }
    for (const [rowIndex, row] of rows.entries()) {
      if (noGridBlockRows.has(rowIndex)) {
        flushCurrentBlock();
        continue;
      }
      if (noGridDataRows.has(rowIndex)) {
        flushCurrentBlock();
        // Every grid column described, no rowData — the measured real shape.
        blocks.push({
          startColumn: 0,
          startRow: rowIndex,
          columnMetadata: columnMetadata(),
        });
        continue;
      }
      currentBlockStart ??= rowIndex;
      currentBlockRows.push({
        values: Array.from(
          { length: columnCount },
          (_, colIndex): GoogleCellData =>
            this._cellData(row[colIndex] ?? null),
        ),
      });
    }
    flushCurrentBlock();
    return blocks;
  }

  // Like Google: under userEnteredValue(formulaValue), a non-formula value comes back as {}; observed: docs/sheets-behaviour.md#reading-formula-text-beside-effective-values.
  private _cellData(cell: FakeCell): GoogleCellData {
    if (cell === null) {
      return {};
    }
    const rich: FakeRichCellValue =
      typeof cell === "object" ? cell : { value: cell };
    const data: GoogleCellData = {
      effectiveValue: fakeValueToExtendedValue(rich.value),
    };
    const formulaValue = fakeCells.formula(rich);
    if (formulaValue !== undefined) {
      data.userEnteredValue = { formulaValue };
    } else if (this.isFormulaOnlyMask && rich.value !== null) {
      data.userEnteredValue = {};
    }
    if (rich.numberFormatType !== undefined && rich.numberFormatType !== "") {
      const { numberFormatType: type, numberFormatPattern: pattern } = rich;
      const numberFormat = {
        type,
        ...(pattern !== undefined ? { pattern } : {}),
      };
      data.effectiveFormat = { numberFormat };
      if (this.masksEnteredNumberFormat) {
        data.userEnteredFormat = { numberFormat };
      }
    }
    if (
      rich.dataValidationConditionType !== undefined &&
      rich.dataValidationConditionType !== ""
    ) {
      data.dataValidation = {
        condition: { type: rich.dataValidationConditionType },
      };
    }
    return data;
  }
}

function fakeValueToExtendedValue(
  value: FakeCellValue,
): GoogleAppsScript.Sheets.Schema.ExtendedValue | undefined {
  if (value === null) {
    return undefined;
  }
  if (typeof value === "string") {
    return { stringValue: value };
  }
  if (typeof value === "number") {
    return { numberValue: value };
  }
  return { boolValue: value };
}

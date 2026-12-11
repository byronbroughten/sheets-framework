import type { FakeCell, FakeCellValue } from "../fakeSheetsService.ts";
import { fakeCells } from "./fakeCells.ts";
import { type DimensionChange, fakeGrid } from "./fakeGrid.ts";
import {
  type FakeSheetState,
  type FakeSpreadsheet,
  fakeSpreadsheet,
} from "./fakeSpreadsheet.ts";
import { unreplayed } from "./unreplayed.ts";

type Response = GoogleAppsScript.Sheets.Schema.Response;
type DimensionRange = GoogleAppsScript.Sheets.Schema.DimensionRange;

// Measured live: ascending is numbers, text, then booleans; descending reverses it.
const sortTypeRanks = { number: 0, string: 1, boolean: 2 } as const;

export const dimensionReplays = {
  // Measured live: a Table append inserts rows at the Table's end, shifting rows below.
  appendCells(
    spreadsheet: FakeSpreadsheet,
    request: GoogleAppsScript.Sheets.Schema.AppendCellsRequest,
  ): Response {
    const fields = fakeCells.fields({
      fieldMask: request.fields,
      requestKind: "appendCells",
    });
    const rows = request.rows ?? [];
    const sheet = fakeSpreadsheet.sheet(spreadsheet, request.sheetId);
    let startRowIndex = fakeGrid.endOfData(sheet);
    let startColumnIndex = 0;
    if (request.tableId !== undefined) {
      const { table } = fakeSpreadsheet.table(spreadsheet, request.tableId);
      startRowIndex = table.endRowIndex;
      startColumnIndex = table.startColumnIndex;
      fakeGrid.insert({
        sheet,
        change: {
          dimension: "ROWS",
          startIndex: startRowIndex,
          count: rows.length,
        },
        isInheritingFromBefore: true,
      });
    }
    for (const [rowOffset, row] of rows.entries()) {
      const rowIndex = startRowIndex + rowOffset;
      sheet.rowCount = Math.max(sheet.rowCount, rowIndex + 1);
      for (const [colOffset, data] of (row.values ?? []).entries()) {
        const colIndex = startColumnIndex + colOffset;
        fakeGrid.updateCell({
          sheet,
          rowIndex,
          colIndex,
          change: (cell) => fakeCells.withCellData({ cell, data, fields }),
        });
      }
    }
    return {};
  },
  // Measured live: rows or columns land past the grid's edge, so nothing on the sheet moves.
  appendDimension(
    spreadsheet: FakeSpreadsheet,
    request: GoogleAppsScript.Sheets.Schema.AppendDimensionRequest,
  ): Response {
    const sheet = fakeSpreadsheet.sheet(spreadsheet, request.sheetId);
    const length = request.length ?? 0;
    if (request.dimension === "ROWS") {
      // Measured before the grown Tables' formula cells, whose writes would raise the count themselves.
      const grownRowCount = sheet.rowCount + length;
      growTablesOnGridEdge(sheet, length);
      sheet.rowCount = grownRowCount;
    } else if (request.dimension === "COLUMNS") {
      sheet.columnCount += length;
    } else {
      throw new Error(
        `appendDimension needs ROWS or COLUMNS, not ${request.dimension}.`,
      );
    }
    return {};
  },
  insertDimension(
    spreadsheet: FakeSpreadsheet,
    request: GoogleAppsScript.Sheets.Schema.InsertDimensionRequest,
  ): Response {
    fakeGrid.insert({
      sheet: fakeSpreadsheet.sheet(spreadsheet, request.range?.sheetId),
      change: dimensionChange(request.range),
      isInheritingFromBefore: request.inheritFromBefore === true,
    });
    return {};
  },
  deleteDimension(
    spreadsheet: FakeSpreadsheet,
    request: GoogleAppsScript.Sheets.Schema.DeleteDimensionRequest,
  ): Response {
    fakeGrid.remove(
      fakeSpreadsheet.sheet(spreadsheet, request.range?.sheetId),
      dimensionChange(request.range),
    );
    return {};
  },
  updateDimensionProperties(
    spreadsheet: FakeSpreadsheet,
    request: GoogleAppsScript.Sheets.Schema.UpdateDimensionPropertiesRequest,
  ): Response {
    if (request.fields !== "hiddenByUser") {
      throw unreplayed(`updateDimensionProperties fields "${request.fields}"`);
    }
    const { dimension, startIndex, count } = dimensionChange(request.range);
    const sheet = fakeSpreadsheet.sheet(spreadsheet, request.range?.sheetId);
    const changed = Array.from({ length: count }, (_, i) => startIndex + i);
    const hidden = new Set(
      dimension === "ROWS" ? sheet.hiddenRowIndexes : sheet.hiddenColumnIndexes,
    );
    for (const index of changed) {
      if (request.properties?.hiddenByUser === true) {
        hidden.add(index);
      } else {
        hidden.delete(index);
      }
    }
    const sorted = [...hidden].sort((a, b) => a - b);
    if (dimension === "ROWS") {
      sheet.hiddenRowIndexes = sorted;
    } else {
      sheet.hiddenColumnIndexes = sorted;
    }
    return {};
  },
  // Measured live: blanks sort last whichever the order.
  sortRange(
    spreadsheet: FakeSpreadsheet,
    request: GoogleAppsScript.Sheets.Schema.SortRangeRequest,
  ): Response {
    const sheet = fakeSpreadsheet.sheet(spreadsheet, request.range?.sheetId);
    const range = fakeGrid.boundedRange(sheet, request.range ?? {});
    const specs = request.sortSpecs ?? [];
    const rowIndexes = Array.from(
      { length: range.endRowIndex - range.startRowIndex },
      (_, i) => range.startRowIndex + i,
    );
    const colIndexes = Array.from(
      { length: range.endColumnIndex - range.startColumnIndex },
      (_, i) => range.startColumnIndex + i,
    );
    const rows = rowIndexes.map((rowIndex) =>
      colIndexes.map((colIndex) =>
        fakeGrid.cell({ sheet, rowIndex, colIndex }),
      ),
    );
    const sorted = [...rows].sort((a, b) => {
      for (const spec of specs) {
        const keyIndex = (spec.dimensionIndex ?? 0) - range.startColumnIndex;
        const order = compareSortKeys({
          a: a[keyIndex] ?? null,
          b: b[keyIndex] ?? null,
          isDescending: spec.sortOrder === "DESCENDING",
        });
        if (order !== 0) return order;
      }
      return 0;
    });
    for (const [rowOffset, row] of sorted.entries()) {
      for (const [colOffset, cell] of row.entries()) {
        fakeGrid.setCell({
          sheet,
          rowIndex: range.startRowIndex + rowOffset,
          colIndex: range.startColumnIndex + colOffset,
          cell,
        });
      }
    }
    return {};
  },
};

// Measured live (sheets-framework#292, #337): every Table ending on the grid's last row grows by the full count, a side-by-side neighbour too.
function growTablesOnGridEdge(sheet: FakeSheetState, length: number): void {
  const edgeTables = sheet.tables.filter(
    (table) => table.endRowIndex === sheet.rowCount,
  );
  for (const table of edgeTables) {
    const lastRowIndex = table.endRowIndex - 1;
    for (let offset = 1; offset <= length; offset++) {
      for (
        let colIndex = table.startColumnIndex;
        colIndex < table.endColumnIndex;
        colIndex++
      ) {
        const source = fakeGrid.cell({
          sheet,
          rowIndex: lastRowIndex,
          colIndex,
        });
        if (typeof source !== "object" || source?.isFormula !== true) continue;
        fakeGrid.setCell({
          sheet,
          rowIndex: lastRowIndex + offset,
          colIndex,
          cell: fakeCells.withValue({
            cell: null,
            value: source.value,
            isFormula: true,
          }),
        });
      }
    }
    table.endRowIndex += length;
  }
}

function dimensionChange(range: DimensionRange | undefined): DimensionChange {
  const dimension = range?.dimension;
  if (dimension !== "ROWS" && dimension !== "COLUMNS") {
    throw new Error(
      `A dimension range needs ROWS or COLUMNS, not ${dimension}.`,
    );
  }
  const startIndex = range?.startIndex ?? 0;
  const endIndex = range?.endIndex;
  if (endIndex === undefined || endIndex <= startIndex) {
    throw new Error(
      `A dimension range needs an end past its start (${startIndex}, ${endIndex}).`,
    );
  }
  return {
    dimension,
    startIndex,
    count: endIndex - startIndex,
  };
}

function compareSortKeys({
  a,
  b,
  isDescending,
}: {
  a: FakeCell;
  b: FakeCell;
  isDescending: boolean;
}): number {
  const aIsBlank = fakeCells.isBlank(a);
  const bIsBlank = fakeCells.isBlank(b);
  if (aIsBlank || bIsBlank) return Number(aIsBlank) - Number(bIsBlank);
  const order = compareValues({ a: fakeCells.value(a), b: fakeCells.value(b) });
  return isDescending ? -order : order;
}

function compareValues({
  a,
  b,
}: {
  a: FakeCellValue;
  b: FakeCellValue;
}): number {
  if (a === null || b === null) return 0;
  const typeOrder =
    sortTypeRanks[typeof a as keyof typeof sortTypeRanks] -
    sortTypeRanks[typeof b as keyof typeof sortTypeRanks];
  if (typeOrder !== 0) return typeOrder;
  if (typeof a === "string" && typeof b === "string") return a.localeCompare(b);
  return Number(a) - Number(b);
}

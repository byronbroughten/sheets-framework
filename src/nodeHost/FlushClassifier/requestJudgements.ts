import type {
  GoogleRequest,
  ModeledRequestVerb,
} from "../../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import { Rfc4180 } from "../Rfc4180.ts";
import { clearedWrites } from "./clearedWrites.ts";
import type {
  BoundedRange,
  CellAfter,
  CellWrite,
  DimensionShift,
  GoogleGridRange,
  IndexSpan,
  ShiftDimension,
} from "./flushClassifierTypes.ts";
import type { FlushTracker } from "./FlushTracker.ts";
import { Grid } from "./Grid.ts";
import type { RequestJudge } from "./RequestJudge.ts";
import { cellAfter } from "./requestJudgements/cellAfter.ts";
import { fieldMask } from "./requestJudgements/fieldMask.ts";

type DimensionRange = GoogleAppsScript.Sheets.Schema.DimensionRange;

// moveDimension isn't built, but is judged ahead of any builder.
export type ClassifiedVerb = ModeledRequestVerb | "moveDimension";

type RequestJudgement<CV extends ClassifiedVerb> = ({
  inner,
  judge,
  tracker,
}: {
  inner: NonNullable<GoogleRequest[CV]>;
  judge: RequestJudge;
  tracker: FlushTracker;
}) => void;

// Pastes that carry values; the rest carry formats, validation or rules only.
const valuePasteTypes: ReadonlySet<string> = new Set([
  "PASTE_NORMAL",
  "PASTE_VALUES",
  "PASTE_FORMULA",
  "PASTE_NO_BORDERS",
]);

// A request kind with no entry here is held as unclassified, so naming a verb in ModeledRequestVerb obliges an entry.
export const requestJudgements: {
  [CV in ClassifiedVerb]: RequestJudgement<CV>;
} = {
  appendCells(): void {},
  appendDimension({ inner: append, tracker }): void {
    tracker.grow({
      sheetGid: append.sheetId ?? 0,
      dimension: shiftDimension(append.dimension),
      count: append.length ?? 0,
    });
  },
  insertDimension({ inner: insert, judge, tracker }): void {
    const range = dimensionSpan(insert.range, judge);
    if (range === undefined) return;
    tracker.shift({ ...range, band: undefined });
  },
  deleteDimension({ inner: remove, judge, tracker }): void {
    const range = dimensionSpan(remove.range, judge);
    if (range === undefined) return;
    judge.delete(
      judge.cellsIn(
        Grid.dimensionRange({
          sheetGid: range.sheetGid,
          dimension: range.dimension,
          span: {
            startIndex: range.startIndex,
            endIndex: range.startIndex + range.count,
          },
        }),
      ),
    );
    tracker.shift({ ...range, count: -range.count, band: undefined });
  },
  insertRange({ inner: insert, judge, tracker }): void {
    const measured = rangeShiftOf(insert, judge);
    if (measured === undefined) return;
    tracker.shift(measured.shift);
  },
  deleteRange({ inner: remove, judge, tracker }): void {
    const measured = rangeShiftOf(remove, judge);
    if (measured === undefined) return;
    judge.delete(Grid.cells(measured.bounded));
    tracker.shift({ ...measured.shift, count: -measured.shift.count });
  },
  copyPaste({ inner: copy, judge, tracker }): void {
    if (!valuePasteTypes.has(copy.pasteType ?? "PASTE_NORMAL")) return;
    if (!copy.source || !copy.destination) {
      judge.holdUnmeasured("a copy without a source or destination");
      return;
    }
    const source = judge.bounded(copy.source);
    const destination = judge.bounded(copy.destination);
    if (!source || !destination) return;
    const sourceHeight = source.rows.endIndex - source.rows.startIndex;
    const sourceWidth = source.cols.endIndex - source.cols.startIndex;
    const pasted = {
      sheetGid: destination.sheetGid,
      rows: tiledSpan(destination.rows, sourceHeight),
      cols: tiledSpan(destination.cols, sourceWidth),
    };
    judge.write(
      Grid.cells(pasted).map((cell) => {
        const after = judge.afterFrom({
          sheetGid: source.sheetGid,
          rowIndex:
            source.rows.startIndex +
            ((cell.rowIndex - pasted.rows.startIndex) % sourceHeight),
          colIndex:
            source.cols.startIndex +
            ((cell.colIndex - pasted.cols.startIndex) % sourceWidth),
        });
        // A copy shifts a formula's relative references, or pastes its result.
        const isValueUntold =
          tracker.hasUntoldChanges || cellAfter.isFormula(after);
        return { cell, after, isValueUntold };
      }),
    );
  },
  cutPaste({ inner: cut, judge, tracker }): void {
    const coordinate = cut.destination;
    if (!cut.source || !coordinate) {
      judge.holdUnmeasured("a cut without a source or destination");
      return;
    }
    const source = judge.bounded(cut.source);
    if (!source) return;
    // Google cuts all the source whatever the paste type, so a paste without values empties it and leaves the destination's values.
    if (!valuePasteTypes.has(cut.pasteType ?? "PASTE_NORMAL")) {
      judge.write(clearedWrites(Grid.cells(source)));
      return;
    }
    // A cell the cut lands on that it also lifts from loses nothing: its content moves with the rest.
    const pasted = Grid.cells(source).map((from) => ({
      cell: Grid.cellAt({
        coordinate,
        rowOffset: from.rowIndex - source.rows.startIndex,
        colOffset: from.colIndex - source.cols.startIndex,
      }),
      after: judge.afterFrom(from),
      isValueUntold: tracker.hasUntoldChanges,
    }));
    judge.write(pasted.filter(({ cell }) => !Grid.isInBounded(source, cell)));
    const pastedKeys = new Set(pasted.map(({ cell }) => Grid.cellKey(cell)));
    const emptied = clearedWrites(
      Grid.cells(source).filter((cell) => !pastedKeys.has(Grid.cellKey(cell))),
    );
    tracker.cut({
      source,
      destination: Grid.cellAt({ coordinate, rowOffset: 0, colOffset: 0 }),
      writes: [
        ...pasted.filter(({ cell }) => Grid.isInBounded(source, cell)),
        ...emptied,
      ],
    });
  },
  moveDimension({ inner: move, judge, tracker }): void {
    const range = dimensionSpan(move.source, judge);
    if (range === undefined) return;
    if (move.destinationIndex === undefined) {
      judge.holdUnmeasured("a move without a destination");
      return;
    }
    tracker.move({
      sheetGid: range.sheetGid,
      dimension: range.dimension,
      startIndex: range.startIndex,
      endIndex: range.startIndex + range.count,
      destinationIndex: move.destinationIndex,
    });
  },
  findReplace({ inner: findReplace, judge }): void {
    judge.holdFindReplace({
      find: findReplace.find ?? "",
      replacement: findReplace.replacement ?? "",
    });
  },
  sortRange({ inner: sort, tracker }): void {
    if (sort.range) tracker.reorder(sort.range);
  },
  updateDimensionProperties(): void {},
  addConditionalFormatRule(): void {},
  updateConditionalFormatRule(): void {},
  deleteConditionalFormatRule(): void {},
  addProtectedRange(): void {},
  deleteProtectedRange(): void {},
  addSheet({ inner: add, tracker }): void {
    const properties = add.properties;
    // A tab Google numbers itself can't be named by a later request in the same flush.
    if (properties?.sheetId === undefined) return;
    tracker.addSheet(properties.sheetId, {
      rowCount: properties.gridProperties?.rowCount ?? 1000,
      columnCount: properties.gridProperties?.columnCount ?? 26,
    });
  },
  deleteSheet({ inner: remove, judge }): void {
    judge.deleteSheet(remove.sheetId ?? 0);
  },
  addTable({ inner: add, tracker }): void {
    if (add.table?.tableId !== undefined) {
      tracker.addTable(add.table.tableId);
    }
  },
  deleteTable({ inner: remove, judge }): void {
    if (remove.tableId === undefined) {
      judge.holdUnmeasured("a Table delete without a tableId");
      return;
    }
    judge.deleteTable(remove.tableId);
  },
  updateSheetProperties({ inner: update, judge }): void {
    if (fieldMask.masks({ fields: update.fields, field: "gridProperties" })) {
      judge.holdSheetResize();
    }
  },
  updateTable({ inner: update, judge }): void {
    if (fieldMask.masks({ fields: update.fields, field: "columnProperties" })) {
      judge.judgeDropdownReset(update.table ?? {});
    }
  },
  updateCells({ inner: update, judge }): void {
    if (
      !fieldMask.masks({ fields: update.fields, field: "userEnteredValue" })
    ) {
      return;
    }
    const rows = update.rows ?? [];
    if (update.range) {
      // A range cell past the rows given is cleared.
      judge.write(
        rangeWrites({
          range: update.range,
          judge,
          afterAt: ({ rowOffset, colOffset }) =>
            cellAfter.written(rows[rowOffset]?.values?.[colOffset]),
        }),
      );
      return;
    }
    if (!update.start) {
      judge.holdUnmeasured("a cell write without a range or start");
      return;
    }
    const start = update.start;
    judge.write(
      rows.flatMap((row, rowOffset) =>
        (row.values ?? []).map((value, colOffset) => ({
          cell: Grid.cellAt({ coordinate: start, rowOffset, colOffset }),
          after: cellAfter.written(value),
        })),
      ),
    );
  },
  setDataValidation(): void {},
  repeatCell({ inner: repeat, judge }): void {
    if (
      !fieldMask.masks({ fields: repeat.fields, field: "userEnteredValue" })
    ) {
      return;
    }
    if (!repeat.range) {
      judge.holdUnmeasured("a repeated cell without a range");
      return;
    }
    const after = cellAfter.written(repeat.cell);
    // Google shifts a repeated formula's relative references at each cell.
    const isValueUntold = cellAfter.isFormula(after);
    judge.write(
      rangeWrites({ range: repeat.range, judge, afterAt: () => after }).map(
        (write) => ({
          ...write,
          isValueUntold,
        }),
      ),
    );
  },
  pasteData({ inner: paste, judge }): void {
    if (!valuePasteTypes.has(paste.type ?? "PASTE_NORMAL")) return;
    const coordinate = paste.coordinate;
    if (paste.html || paste.delimiter === undefined || !coordinate) {
      judge.holdUnmeasured("a paste that isn't delimited text at a cell");
      return;
    }
    judge.write(
      Rfc4180.records({
        data: paste.data ?? "",
        delimiter: paste.delimiter,
      }).flatMap((record, rowOffset) =>
        record.map((field, colOffset) => ({
          cell: Grid.cellAt({ coordinate, rowOffset, colOffset }),
          after: cellAfter.pasted(field),
          isValueUntold: cellAfter.mayParsePasted(field),
        })),
      ),
    );
  },
};

function shiftDimension(dimension: string | undefined): ShiftDimension {
  return dimension === "COLUMNS" ? "COLUMNS" : "ROWS";
}

interface DimensionSpan {
  sheetGid: number;
  dimension: ShiftDimension;
  startIndex: number;
  count: number;
}

function dimensionSpan(
  range: DimensionRange | undefined,
  judge: RequestJudge,
): DimensionSpan | undefined {
  if (range?.endIndex === undefined) {
    judge.holdUnmeasured("rows or columns without an end index");
    return undefined;
  }
  const startIndex = range.startIndex ?? 0;
  return {
    sheetGid: range.sheetId ?? 0,
    dimension: shiftDimension(range.dimension),
    startIndex,
    count: range.endIndex - startIndex,
  };
}

interface RangeShiftRequest {
  range?: GoogleGridRange;
  shiftDimension?: string;
}

interface MeasuredRangeShift {
  bounded: BoundedRange;
  // As an insert counts it; a delete negates the count.
  shift: DimensionShift;
}

function rangeShiftOf(
  request: RangeShiftRequest,
  judge: RequestJudge,
): MeasuredRangeShift | undefined {
  if (
    !request.range ||
    request.shiftDimension === undefined ||
    request.shiftDimension === ""
  ) {
    judge.holdUnmeasured("a range shift without a range or shift dimension");
    return undefined;
  }
  const bounded = judge.bounded(request.range);
  if (bounded === undefined) return undefined;
  const dimension = shiftDimension(request.shiftDimension);
  const along = Grid.spanAlong(bounded, dimension);
  return {
    bounded,
    shift: {
      sheetGid: bounded.sheetGid,
      dimension,
      startIndex: along.startIndex,
      count: along.endIndex - along.startIndex,
      band: Grid.spanAcross(bounded, dimension),
    },
  };
}

function rangeWrites({
  range,
  judge,
  afterAt,
}: {
  range: GoogleGridRange;
  judge: RequestJudge;
  afterAt: ({
    rowOffset,
    colOffset,
  }: {
    rowOffset: number;
    colOffset: number;
  }) => CellAfter;
}): CellWrite[] {
  return judge.cellsIn(range).map((cell) => ({
    cell,
    after: afterAt({
      rowOffset: cell.rowIndex - (range.startRowIndex ?? 0),
      colOffset: cell.colIndex - (range.startColumnIndex ?? 0),
    }),
  }));
}

// A destination a whole number of copies long takes them all; any other takes one.
function tiledSpan(span: IndexSpan, sourceLength: number): IndexSpan {
  const length = span.endIndex - span.startIndex;
  const tiledLength =
    length >= sourceLength && length % sourceLength === 0
      ? length
      : sourceLength;
  return {
    startIndex: span.startIndex,
    endIndex: span.startIndex + tiledLength,
  };
}

import type { GoogleRequest } from "../../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type { SheetValue } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type { RequestVerb } from "../FlushClassifier/flushClassifierTypes.ts";
import { fieldMask } from "../FlushClassifier/requestJudgements/fieldMask.ts";

// The requests known to move no cell, so one after them still writes at the row read before the flush.
const inPlaceVerbs: ReadonlySet<string> = new Set<RequestVerb>([
  "updateCells",
  "repeatCell",
  "pasteData",
  "setDataValidation",
  "updateDimensionProperties",
  "addConditionalFormatRule",
  "updateConditionalFormatRule",
  "deleteConditionalFormatRule",
]);

export interface RowIdsAfterFillProps {
  // An ID column read before the flush, from the tab's first row.
  idsBefore: SheetValue[];
  sheetGid: number;
  idColIndex: number;
  topDataRowIndex: number;
  requests: GoogleRequest[];
}

interface WrittenId {
  rowIndex: number;
  rowId: string;
}

// The ID column with each blank body cell the flush fills holding the ID it writes there.
export function rowIdsAfterFill(props: RowIdsAfterFillProps): SheetValue[] {
  const { idsBefore, topDataRowIndex } = props;
  const writtenIds = leadingInPlace(props.requests).flatMap((request) =>
    writtenIdsOf(request, props),
  );
  const idsByRow = new Map(
    writtenIds.map(({ rowIndex, rowId }) => [rowIndex, rowId]),
  );
  const rowIds = [...idsBefore];
  const takenIds = new Set(idsBefore.map(String));
  for (const [rowIndex, rowId] of idsByRow) {
    if (rowIndex < topDataRowIndex) continue;
    if ((idsBefore[rowIndex] ?? "") !== "") continue;
    // Another row's saved cells are keyed by it.
    if (takenIds.has(rowId)) continue;
    takenIds.add(rowId);
    while (rowIds.length < rowIndex) rowIds.push("");
    rowIds[rowIndex] = rowId;
  }
  return rowIds;
}

function leadingInPlace(requests: GoogleRequest[]): GoogleRequest[] {
  const end = requests.findIndex(
    (request) => !Object.keys(request).every((verb) => inPlaceVerbs.has(verb)),
  );
  return end === -1 ? requests : requests.slice(0, end);
}

// Only updateCells over one cell, which is how every fill writes an ID.
function writtenIdsOf(
  { updateCells }: GoogleRequest,
  { sheetGid, idColIndex }: RowIdsAfterFillProps,
): WrittenId[] {
  if (updateCells?.range === undefined) return [];
  const { range, rows = [], fields } = updateCells;
  const rowIndex = range.startRowIndex ?? 0;
  if (
    (range.sheetId ?? 0) !== sheetGid ||
    (range.startColumnIndex ?? 0) !== idColIndex ||
    range.endColumnIndex !== idColIndex + 1 ||
    range.endRowIndex !== rowIndex + 1 ||
    !fieldMask.masks(fields, "userEnteredValue")
  ) {
    return [];
  }
  const rowId = rows[0]?.values?.[0]?.userEnteredValue?.stringValue;
  return rowId === undefined || rowId === "" ? [] : [{ rowIndex, rowId }];
}

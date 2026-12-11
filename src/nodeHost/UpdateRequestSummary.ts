import { Obj } from "@byronbroughten/utils/obj";

import type {
  GoogleRequest,
  ModeledRequestVerb,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import { loneTableConfigOnGid } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { colLetters } from "./colLetters.ts";
import { ExtVal } from "./ExtVal.ts";
import { Rfc4180 } from "./Rfc4180.ts";

type GoogleUpdateRequest = GoogleRequest;
type GoogleGridRange = GoogleAppsScript.Sheets.Schema.GridRange;
type RowData = GoogleAppsScript.Sheets.Schema.RowData;
type DimensionRange = GoogleAppsScript.Sheets.Schema.DimensionRange;

const layoutLimits = {
  maxSampleValues: 4,
  maxRawChars: 120,
  subjectWidth: 24,
  countWidth: 14,
} as const;
const findReplaceFlags = [
  "matchCase",
  "matchEntireCell",
  "searchByRegex",
  "includeFormulas",
] as const;

type RequestVerb = keyof GoogleUpdateRequest;

export interface UpdateRequestSummaryProps {
  requests: GoogleUpdateRequest[];
}

// One line per request, so the preview is read rather than waved through.
export class UpdateRequestSummary {
  static init(requests: GoogleUpdateRequest[]): UpdateRequestSummary {
    return new UpdateRequestSummary({ requests });
  }

  private requests: GoogleUpdateRequest[];

  constructor({ requests }: UpdateRequestSummaryProps) {
    this.requests = requests;
  }

  get isEmpty(): boolean {
    return this.requests.length === 0;
  }
  get count(): number {
    return this.requests.length;
  }
  get json(): string {
    return JSON.stringify({ requests: this.requests }, null, 2);
  }
  get lines(): string[] {
    return this.requests.map(line);
  }
}

function line(request: GoogleUpdateRequest): string {
  const verb = requestVerb(request);
  if (verb === undefined) return "(empty request)";
  return [verb.padEnd(26), body(verb, request)].join(" ");
}

function requestVerb(request: GoogleUpdateRequest): RequestVerb | undefined {
  return Obj.keys(request)[0];
}

function body(verb: RequestVerb, request: GoogleUpdateRequest): string {
  if (Obj.isKey(requestBody, verb)) return modeledBody(verb, request);
  return rawBody(request, verb);
}

function modeledBody<RV extends ModeledRequestVerb>(
  verb: RV,
  request: GoogleUpdateRequest,
): string {
  return requestBody[verb](request[verb]);
}

const requestBody: {
  [RV in ModeledRequestVerb]: (inner: GoogleUpdateRequest[RV]) => string;
} = {
  updateCells(
    updateCells: GoogleAppsScript.Sheets.Schema.UpdateCellsRequest | undefined,
  ): string {
    return columns({
      subject: label.range(updateCells?.range),
      count: `${cellCount(updateCells?.rows)} cell(s)`,
      values: label.values(updateCells?.rows),
      fields: label.fields(updateCells?.fields),
    });
  },
  repeatCell(
    repeatCell: GoogleAppsScript.Sheets.Schema.RepeatCellRequest | undefined,
  ): string {
    const range = repeatCell?.range;
    return columns({
      subject: label.range(range),
      count: `${rangeCellCount(range)} cell(s)`,
      values: label.values([{ values: [repeatCell?.cell ?? {}] }]),
      fields: label.fields(repeatCell?.fields),
    });
  },
  setDataValidation(
    setDataValidation:
      | GoogleAppsScript.Sheets.Schema.SetDataValidationRequest
      | undefined,
  ): string {
    const range = setDataValidation?.range;
    return columns({
      subject: label.range(range),
      count: `${rangeCellCount(range)} cell(s)`,
      values: setDataValidation?.rule?.condition?.type ?? "",
      fields: "",
    });
  },
  appendCells(
    appendCells: GoogleAppsScript.Sheets.Schema.AppendCellsRequest | undefined,
  ): string {
    return columns({
      subject: label.sheet(appendCells?.sheetId),
      count: `${appendCells?.rows?.length ?? 0} row(s)`,
      values: label.values(appendCells?.rows),
      fields: label.fields(appendCells?.fields),
    });
  },
  appendDimension(
    append: GoogleAppsScript.Sheets.Schema.AppendDimensionRequest | undefined,
  ): string {
    const dimension = (append?.dimension ?? "ROWS").toLowerCase();
    return columns({
      subject: label.sheet(append?.sheetId),
      count: `append ${append?.length ?? 0} ${dimension}`,
      values: "",
      fields: "",
    });
  },
  insertRange(
    insert: GoogleAppsScript.Sheets.Schema.InsertRangeRequest | undefined,
  ): string {
    return rangeShiftBody(insert, "insert");
  },
  deleteRange(
    remove: GoogleAppsScript.Sheets.Schema.DeleteRangeRequest | undefined,
  ): string {
    return rangeShiftBody(remove, "delete");
  },
  copyPaste(
    copy: GoogleAppsScript.Sheets.Schema.CopyPasteRequest | undefined,
  ): string {
    return columns({
      subject: label.range(copy?.destination),
      count: `${rangeCellCount(copy?.destination)} cell(s)`,
      values: `from ${label.range(copy?.source)}`,
      fields: copy?.pasteType ?? "",
    });
  },
  cutPaste(
    cut: GoogleAppsScript.Sheets.Schema.CutPasteRequest | undefined,
  ): string {
    return columns({
      subject: label.range(cut?.source),
      count: `${rangeCellCount(cut?.source)} cell(s)`,
      values: `to ${label.coordinate(cut?.destination)}`,
      fields: cut?.pasteType ?? "",
    });
  },
  insertDimension(
    insert: GoogleAppsScript.Sheets.Schema.InsertDimensionRequest | undefined,
  ): string {
    return dimensionBody({ range: insert?.range, verb: "insert" });
  },
  deleteDimension(
    remove: GoogleAppsScript.Sheets.Schema.DeleteDimensionRequest | undefined,
  ): string {
    return dimensionBody({ range: remove?.range, verb: "delete" });
  },
  updateDimensionProperties(
    update:
      | GoogleAppsScript.Sheets.Schema.UpdateDimensionPropertiesRequest
      | undefined,
  ): string {
    return dimensionBody({
      range: update?.range,
      verb: dimensionUpdateVerb(update),
      fields: update?.fields,
    });
  },
  sortRange(
    sortRange: GoogleAppsScript.Sheets.Schema.SortRangeRequest | undefined,
  ): string {
    const spec = sortRange?.sortSpecs?.[0];
    const column = colLetters(spec?.dimensionIndex ?? 0);
    const order = (spec?.sortOrder ?? "ASCENDING").toLowerCase();
    return columns({
      subject: label.range(sortRange?.range),
      count: `by column ${column} ${order}`,
      values: "",
      fields: "",
    });
  },
  // The count lives in a response a dry run never gets, so the line can't claim one.
  findReplace(
    findReplace: GoogleAppsScript.Sheets.Schema.FindReplaceRequest | undefined,
  ): string {
    return columns({
      subject: label.findReplaceScope(findReplace),
      count: "matching cells",
      values: `"${findReplace?.find ?? ""}" → "${findReplace?.replacement ?? ""}"`,
      fields: label.findReplaceFlags(findReplace),
    });
  },
  pasteData(
    pasteData: GoogleAppsScript.Sheets.Schema.PasteDataRequest | undefined,
  ): string {
    const coordinate = pasteData?.coordinate;
    const startRowIndex = coordinate?.rowIndex ?? 0;
    const startColumnIndex = coordinate?.columnIndex ?? 0;
    const records = Rfc4180.records({
      data: pasteData?.data ?? "",
      delimiter: pasteData?.delimiter ?? "\t",
    });
    const rowCount = records.length;
    const range = coordinate && {
      sheetId: coordinate.sheetId,
      startRowIndex,
      endRowIndex: startRowIndex + rowCount,
      startColumnIndex,
      endColumnIndex: startColumnIndex + 1,
    };
    return columns({
      subject: label.range(range),
      count: `${rowCount} row(s)`,
      values: (records[0]?.[0] ?? "").replaceAll("\n", " "),
      fields: pasteData?.type ?? "",
    });
  },
  addConditionalFormatRule(
    add:
      | GoogleAppsScript.Sheets.Schema.AddConditionalFormatRuleRequest
      | undefined,
  ): string {
    const range = add?.rule?.ranges?.[0];
    const conditionType = add?.rule?.booleanRule?.condition?.type ?? "";
    return columns({
      subject: label.range(range),
      count: "prepend",
      values: conditionType,
      fields: "",
    });
  },
  updateConditionalFormatRule(
    update:
      | GoogleAppsScript.Sheets.Schema.UpdateConditionalFormatRuleRequest
      | undefined,
  ): string {
    const range = update?.rule?.ranges?.[0];
    const conditionType = update?.rule?.booleanRule?.condition?.type ?? "";
    return columns({
      subject: label.range(range),
      count: `index ${update?.index ?? ""}`,
      values: conditionType,
      fields: "",
    });
  },
  deleteConditionalFormatRule(
    remove:
      | GoogleAppsScript.Sheets.Schema.DeleteConditionalFormatRuleRequest
      | undefined,
  ): string {
    return columns({
      subject: label.sheet(remove?.sheetId),
      count: `index ${remove?.index ?? ""}`,
      values: "",
      fields: "",
    });
  },
  addProtectedRange(
    add: GoogleAppsScript.Sheets.Schema.AddProtectedRangeRequest | undefined,
  ): string {
    const protection = add?.protectedRange;
    const kind = protection?.warningOnly === true ? "warning" : "lock";
    return columns({
      subject: label.range(protection?.range),
      count: kind,
      values: protection?.description ?? "",
      fields: "",
    });
  },
  deleteProtectedRange(
    remove:
      | GoogleAppsScript.Sheets.Schema.DeleteProtectedRangeRequest
      | undefined,
  ): string {
    return columns({
      subject: label.gid(undefined),
      count: `id ${remove?.protectedRangeId ?? ""}`,
      values: "",
      fields: "",
    });
  },
  // The tab isn't fetched yet, so the GID prints as a number rather than a config name.
  addSheet(
    add: GoogleAppsScript.Sheets.Schema.AddSheetRequest | undefined,
  ): string {
    const properties = add?.properties;
    const grid = properties?.gridProperties;
    return columns({
      subject: label.gid(properties?.sheetId),
      count: "add tab",
      values: `${properties?.title ?? ""} (${grid?.rowCount ?? 0} rows × ${grid?.columnCount ?? 0} cols)`,
      fields: "",
    });
  },
  deleteSheet(
    remove: GoogleAppsScript.Sheets.Schema.DeleteSheetRequest | undefined,
  ): string {
    return columns({
      subject: label.sheet(remove?.sheetId),
      count: "delete tab",
      values: "",
      fields: "",
    });
  },
  addTable(
    add: GoogleAppsScript.Sheets.Schema.AddTableRequest | undefined,
  ): string {
    const table = add?.table;
    const columnProperties = table?.columnProperties;
    return columns({
      subject: label.table(table),
      count: `add ${columnProperties?.length ?? 0} cols`,
      values: `${table?.name ?? ""} (${label.tableColumns(columnProperties)})`,
      fields: "",
    });
  },
  deleteTable(
    remove: GoogleAppsScript.Sheets.Schema.DeleteTableRequest | undefined,
  ): string {
    return columns({
      subject: label.tableId(remove?.tableId),
      count: "delete Table",
      values: "",
      fields: "",
    });
  },
  updateTable(
    update: GoogleAppsScript.Sheets.Schema.UpdateTableRequest | undefined,
  ): string {
    const table = update?.table;
    const tableId = label.tableId(table?.tableId);
    if (update?.fields === "name") {
      return columns({
        subject: tableId,
        count: "name",
        values: table?.name ?? "",
        fields: label.fields(update.fields),
      });
    }
    if (update?.fields === "range") {
      return columns({
        subject: tableId,
        count: "range",
        values: label.range(table?.range),
        fields: label.fields(update.fields),
      });
    }
    return columns({
      subject: tableId,
      count: `${table?.columnProperties?.length ?? 0} cols`,
      values: label.tableColumns(table?.columnProperties),
      fields: label.fields(update?.fields),
    });
  },
  updateSheetProperties(
    update:
      | GoogleAppsScript.Sheets.Schema.UpdateSheetPropertiesRequest
      | undefined,
  ): string {
    const properties = update?.properties;
    return columns({
      subject: label.sheet(properties?.sheetId),
      count: "title",
      values: properties?.title ?? "",
      fields: label.fields(update?.fields),
    });
  },
};

// The opening's own line format: no type layer to read it through.
function rawBody(request: GoogleUpdateRequest, verb: RequestVerb): string {
  const inner = request[verb];
  const json = JSON.stringify(inner ?? {});
  return columns({
    subject: label.sheet(sheetIdOf(inner)),
    count: "",
    values:
      json.length > layoutLimits.maxRawChars
        ? `${json.slice(0, layoutLimits.maxRawChars)}…`
        : json,
    fields: "",
  });
}

function dimensionUpdateVerb(
  update:
    | GoogleAppsScript.Sheets.Schema.UpdateDimensionPropertiesRequest
    | undefined,
): DimensionVerb {
  if (update?.fields !== "hiddenByUser") return "update";
  return update.properties?.hiddenByUser === true ? "hide" : "unhide";
}

type DimensionVerb = "insert" | "delete" | "hide" | "unhide" | "update";

function dimensionBody({
  range,
  verb,
  fields,
}: {
  range: DimensionRange | undefined;
  verb: DimensionVerb;
  fields?: string;
}): string {
  const dimension = (range?.dimension ?? "ROWS").toLowerCase();
  const startIndex = range?.startIndex ?? 0;
  const endIndex = range?.endIndex ?? startIndex;
  const span = label.dimensionSpan({ dimension, startIndex, endIndex });
  return columns({
    subject: `${label.sheet(range?.sheetId)}!${span}`,
    count: `${verb} ${endIndex - startIndex} ${dimension}`,
    values: "",
    fields: label.fields(fields),
  });
}

function rangeShiftBody(
  shift: { range?: GoogleGridRange; shiftDimension?: string } | undefined,
  verb: "insert" | "delete",
): string {
  const range = shift?.range;
  const isColumns = shift?.shiftDimension === "COLUMNS";
  const count = isColumns
    ? (range?.endColumnIndex ?? 0) - (range?.startColumnIndex ?? 0)
    : (range?.endRowIndex ?? 0) - (range?.startRowIndex ?? 0);
  return columns({
    subject: label.range(range),
    count: `${verb} ${count} ${isColumns ? "columns" : "rows"}`,
    values: "",
    fields: "",
  });
}

function columns({
  subject,
  count,
  values,
  fields,
}: {
  subject: string;
  count: string;
  values: string;
  fields: string;
}): string {
  return [
    subject.padEnd(layoutLimits.subjectWidth),
    count.padEnd(layoutLimits.countWidth),
    values,
    fields,
  ]
    .join(" ")
    .trimEnd();
}

const label = {
  // An absent bound really is open-ended, so it renders open rather than as one cell.
  range(
    range: GoogleGridRange | undefined,
    sheetLabelOverride?: string,
  ): string {
    if (!range) return "(no range)";
    const sheetLabel = sheetLabelOverride ?? label.sheet(range.sheetId);
    const hasBound =
      range.startRowIndex !== undefined ||
      range.endRowIndex !== undefined ||
      range.startColumnIndex !== undefined ||
      range.endColumnIndex !== undefined;
    if (!hasBound) {
      return `${sheetLabel}!sheet`;
    }
    const { startRowIndex = 0, endRowIndex, endColumnIndex } = range;
    const startCell = `${colLetters(range.startColumnIndex ?? 0)}${startRowIndex + 1}`;
    const endColumn =
      endColumnIndex === undefined ? "" : colLetters(endColumnIndex - 1);
    return `${sheetLabel}!${startCell}:${endColumn}${endRowIndex ?? ""}`;
  },
  // An added Table's tab isn't fetched yet, so it prints by GID rather than config name.
  table(table: GoogleAppsScript.Sheets.Schema.Table | undefined): string {
    return label.range(table?.range, label.gid(table?.range?.sheetId));
  },
  tableId(tableId: string | undefined): string {
    return tableId ?? "(no table)";
  },
  coordinate(
    coordinate: GoogleAppsScript.Sheets.Schema.GridCoordinate | undefined,
  ): string {
    if (!coordinate) return "(no cell)";
    const cell = `${colLetters(coordinate.columnIndex ?? 0)}${(coordinate.rowIndex ?? 0) + 1}`;
    return `${label.sheet(coordinate.sheetId)}!${cell}`;
  },
  tableColumns(
    columnProperties:
      | GoogleAppsScript.Sheets.Schema.TableColumnProperties[]
      | undefined,
  ): string {
    return [...(columnProperties ?? [])]
      .sort((a, b) => (a.columnIndex ?? 0) - (b.columnIndex ?? 0))
      .map(
        (column) =>
          `${column.columnName ?? `col ${column.columnIndex ?? 0}`}: ${column.columnType ?? "—"}`,
      )
      .join(", ");
  },
  values(rows: RowData[] | undefined): string {
    const values = (rows ?? []).flatMap((row) =>
      (row.values ?? []).map((cell) => ExtVal.label(cell.userEnteredValue)),
    );
    if (values.length === 0) return "(no values)";
    const shown = values.slice(0, layoutLimits.maxSampleValues).join(", ");
    return values.length > layoutLimits.maxSampleValues ? `${shown}, …` : shown;
  },
  fields(fields: string | undefined): string {
    return fields !== undefined && fields !== "" ? `[${fields}]` : "";
  },
  sheet(sheetGid: number | undefined): string {
    if (sheetGid === undefined) return label.gid(sheetGid);
    return loneTableConfigOnGid(sheetGid)?.tableKey ?? label.gid(sheetGid);
  },
  gid(sheetGid: number | undefined): string {
    return sheetGid === undefined ? "(no sheet)" : `gid ${sheetGid}`;
  },
  dimensionSpan({
    dimension,
    startIndex,
    endIndex,
  }: {
    dimension: string;
    startIndex: number;
    endIndex: number;
  }): string {
    if (dimension === "columns") {
      return `${colLetters(startIndex)}:${colLetters(endIndex - 1)}`;
    }
    return `${startIndex + 1}:${endIndex}`;
  },
  findReplaceScope(
    findReplace: GoogleAppsScript.Sheets.Schema.FindReplaceRequest | undefined,
  ): string {
    if (findReplace?.allSheets) return "every sheet";
    if (findReplace?.sheetId !== undefined) {
      return `${label.sheet(findReplace.sheetId)}!all`;
    }
    return label.range(findReplace?.range);
  },
  findReplaceFlags(
    findReplace: GoogleAppsScript.Sheets.Schema.FindReplaceRequest | undefined,
  ): string {
    const flags = findReplaceFlags.filter((flag) => findReplace?.[flag]);
    if (flags.length === 0) return "(no flags)";
    return flags.join(", ");
  },
};

function cellCount(rows: RowData[] | undefined): number {
  return (rows ?? []).reduce(
    (count, row) => count + (row.values?.length ?? 0),
    0,
  );
}

function rangeCellCount(range: GoogleGridRange | undefined): number {
  const {
    startRowIndex = 0,
    endRowIndex = 0,
    startColumnIndex = 0,
  } = range ?? {};
  const endColumnIndex = range?.endColumnIndex ?? startColumnIndex + 1;
  return (endRowIndex - startRowIndex) * (endColumnIndex - startColumnIndex);
}

// An unmodelled request may still name a sheet, and usually does.
function sheetIdOf(inner: object | undefined): number | undefined {
  const sheetId = (inner as { sheetId?: unknown } | undefined)?.sheetId;
  return typeof sheetId === "number" ? sheetId : undefined;
}

import { Obj } from "@byronbroughten/utils/obj";

import {
  GoogleSheetsAPI,
  type ModeledRequestVerb,
  type SheetsAdvancedTransport,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import { installRawSource } from "../00_Source/RawSource/installedRawSource.ts";
import {
  type DropdownStyleReset,
  refusesDropdownStyleReset,
} from "../00_Source/RawSource/RawSource.ts";
import { cellReplays } from "./fakeSheetsService/cellReplays.ts";
import { dimensionReplays } from "./fakeSheetsService/dimensionReplays.ts";
import { FakeGoogleRefusal } from "./fakeSheetsService/FakeGoogleRefusal.ts";
import { FakeGridPayload } from "./fakeSheetsService/FakeGridPayload.ts";
import {
  type FakeSheetState,
  type FakeSpreadsheet,
  fakeSpreadsheet,
  loneTableId,
} from "./fakeSheetsService/fakeSpreadsheet.ts";
import { fakeTables } from "./fakeSheetsService/fakeTables.ts";
import { type FakeGridView, gridView } from "./fakeSheetsService/gridView.ts";
import { rangeReplays } from "./fakeSheetsService/rangeReplays.ts";
import { ruleReplays } from "./fakeSheetsService/ruleReplays.ts";
import { sheetReplays } from "./fakeSheetsService/sheetReplays.ts";
import { tableReplays } from "./fakeSheetsService/tableReplays.ts";
import { unreplayed } from "./fakeSheetsService/unreplayed.ts";

type BatchUpdateRequest =
  GoogleAppsScript.Sheets.Schema.BatchUpdateSpreadsheetRequest;
type BatchUpdateResponse =
  GoogleAppsScript.Sheets.Schema.BatchUpdateSpreadsheetResponse;
type GridRange = GoogleAppsScript.Sheets.Schema.GridRange;
type Request = GoogleAppsScript.Sheets.Schema.Request;
type Table = GoogleAppsScript.Sheets.Schema.Table;

type FakeFetch =
  | { kind: "get" }
  | { kind: "getByDataFilter"; filterRanges: GridRange[] };
type Response = GoogleAppsScript.Sheets.Schema.Response;

export { loneTableId as fakeTableId };
export const fakeSpreadsheetId = "fake-spreadsheet";
export const fakeTimeZone = "America/Chicago";

/** A cell's value as `CellRaw` reads it, `null` for an empty cell ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
export type FakeCellValue = string | number | boolean | null;

/** A cell's value plus its live formula and number-format facts ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
export interface FakeRichCellValue {
  value: FakeCellValue;
  isFormula?: boolean;
  formula?: string;
  numberFormatType?: string;
  numberFormatPattern?: string;
  dataValidationConditionType?: string;
  backgroundColor?: GoogleAppsScript.Sheets.Schema.Color;
}
export type FakeCell = FakeCellValue | FakeRichCellValue;

// Rows counted up from a Table's header, base 0: 3 is its column ID row, 1 its action row.
export type FakeHeadRowOffset = 0 | 1 | 2 | 3;

export interface FakeTable {
  /** Omit for `fake-table-<gid>`, or `fake-table-<gid>-<i>` for the sheet's Table at index i > 0. */
  tableId?: string;
  /** Head-row cells keyed by offset above the header, written from the Table's first column. */
  headRows?: Partial<Record<FakeHeadRowOffset, readonly FakeCell[]>>;
  endRowIndex: number;
  /** Narrower than the widest row, as the payload describes every grid column ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
  endColumnIndex?: number;
  /** Override to misplace the Table ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
  startRowIndex?: number;
  startColumnIndex?: number;
  /** Omit to leave the Table unnamed in the payload ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
  name?: string;
  /** A column's validation condition values, by absolute column index ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
  columnValidationValues?: Record<number, string[]>;
  /** Independent of the values ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
  columnValidationConditionTypes?: Record<number, string>;
  /** An absent column reads as Automatic ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
  columnTypes?: Record<number, string>;
}

export interface FakeSheetProperties {
  sheetId: number;
  title: string;
  hidden?: boolean;
  tabColorStyle?: GoogleAppsScript.Sheets.Schema.ColorStyle;
  frozenRowCount?: number;
  frozenColumnCount?: number;
  /** Literal sheet row indexes, lining up with `tableLayout` ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
  rows?: readonly (readonly FakeCell[])[];
  /** Shorthand for `tables: [table]`; a data-row read needs one ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
  table?: FakeTable;
  tables?: readonly FakeTable[]; // Every Table on the sheet, in place of `table`; the filter hatch withholds them all.
  /** Read by `get` only, in Sheets order ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
  conditionalFormats?: GoogleAppsScript.Sheets.Schema.ConditionalFormatRule[];
  /** Left out of a read that doesn't ask for them ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
  protectedRanges?: GoogleAppsScript.Sheets.Schema.ProtectedRange[];
  /** Rows that come back as a block with no `rowData`, as a blank row inside the grid does ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
  rowsWithNoGridData?: readonly number[];
  /** Rows that come back with no block at all, as a row past the populated grid does ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
  rowsWithNoGridBlock?: readonly number[];
}

export interface FakeSheetsServiceOptions {
  sheets?: FakeSheetProperties[];
  /** The spreadsheet's `properties.timeZone`; `null` leaves it out of every response. */
  timeZone?: string | null;
  /** Counts batch updates without replaying them, as the Node host's dry run sends none. */
  isDryRun?: boolean;
  /** Returns every Table on `getByDataFilter`, not only those a filter's range overlaps as Sheets does. */
  isEveryTableInFilteredFetch?: boolean;
  /** Leaves a Table column's name and rule out of a read whose mask leaves them out, as Sheets does; unset, every read carries them. */
  hasMaskedColumnProperties?: boolean;
  /** Runs before each batch update replays; a throw stands in for a host refusing the flush. */
  beforeEachBatchUpdate?: () => void;
  /** The Apps Script host's app setting, defaulting to "ask", which refuses a send that resets a dropdown's style. */
  dropdownStyleReset?: DropdownStyleReset;
  /** Edits the fake spreadsheet after each replayed batch update, standing in for Sheets keeping a value other than the one sent. */
  afterEachBatchUpdate?: (spreadsheet: FakeSpreadsheet) => void;
}

export interface FakeSheetsService {
  /** How many batch updates were sent, for a test whose name states a round-trip cost. */
  batchUpdateCount(): number;
  /** The fake spreadsheet as every replayed batch update left it. */
  grid: FakeGridView;
  /** Every resource object passed to `Sheets.Spreadsheets.getByDataFilter`, in call order. */
  getByDataFilterCalls: object[];
  /** The params of every `Sheets.Spreadsheets.get` call, in call order. */
  getCalls: { fields?: string }[];
  /** The fake Sheets service itself, for a read under a field mask the installed adapter doesn't send. */
  sheets: SheetsAdvancedTransport;
}

/** Pads a sparse `{ rowIndex: cells }` map so array position is the sheet row index ([testing](../../docs/testing.md#fixture-sheets-tables-head-rows-and-absent-rows)). */
export function buildGridRows(
  rowsByIndex: Record<number, readonly FakeCell[]>,
): FakeCell[][] {
  const maxRowIndex = Math.max(0, ...Object.keys(rowsByIndex).map(Number));
  return Array.from({ length: maxRowIndex + 1 }, (_, rowIndex) => [
    ...(rowsByIndex[rowIndex] ?? []),
  ]);
}

export function stubSheetsService(
  options: FakeSheetsServiceOptions = {},
): FakeSheetsService {
  const spreadsheet = fakeSpreadsheet.init(options.sheets ?? []);
  const timeZone =
    options.timeZone === undefined ? fakeTimeZone : options.timeZone;
  let sentBatchCount = 0;
  const getByDataFilterCalls: object[] = [];
  const getCalls: { fields?: string }[] = [];

  function sheetsResponse(
    fetch: FakeFetch,
    fields?: string,
  ): GoogleAppsScript.Sheets.Schema.Spreadsheet {
    const isFilteredFetch = fetch.kind === "getByDataFilter";
    function googleTables(sheet: FakeSheetState): Table[] | undefined {
      if (fetch.kind === "get" || options.isEveryTableInFilteredFetch) {
        return fakeTables.googleTables(sheet);
      }
      return fakeTables.googleTablesOverlapping(sheet, fetch.filterRanges);
    }
    // The fake returns every sheet's cell data whatever the range and gates tab properties by field-mask substring; narrower reads are modelled only when a test depends on one.
    // Like Google: getByDataFilter drops rules, and an empty list is omitted.
    const includeConditionalFormats =
      !isFilteredFetch &&
      (fields === undefined || fields.includes("conditionalFormats"));
    const includeProtectedRanges =
      !isFilteredFetch &&
      (fields === undefined || fields.includes("protectedRanges"));
    const includeTimeZone =
      timeZone !== null &&
      (fields === undefined || fields.includes("timeZone"));
    const includeGridSize =
      fields === undefined ||
      fields.includes("gridProperties(rowCount,columnCount");
    const includeTabProperties =
      fields === undefined || fields.includes("hidden,tabColorStyle");
    const gridPayload = new FakeGridPayload(fields);
    return {
      ...(includeTimeZone ? { properties: { timeZone } } : {}),
      sheets: spreadsheet.sheets.map(
        (sheet): GoogleAppsScript.Sheets.Schema.Sheet => ({
          properties: {
            sheetId: sheet.sheetId,
            title: sheet.title,
            // Like Google: a false hidden and a zero frozen count are omitted.
            ...(includeTabProperties && sheet.hidden ? { hidden: true } : {}),
            ...(includeTabProperties && sheet.tabColorStyle !== undefined
              ? { tabColorStyle: sheet.tabColorStyle }
              : {}),
            ...(includeGridSize
              ? {
                  gridProperties: {
                    rowCount: sheet.rowCount,
                    columnCount: sheet.columnCount,
                    ...(sheet.frozenRowCount !== undefined &&
                    sheet.frozenRowCount !== 0
                      ? { frozenRowCount: sheet.frozenRowCount }
                      : {}),
                    ...(sheet.frozenColumnCount !== undefined &&
                    sheet.frozenColumnCount !== 0
                      ? { frozenColumnCount: sheet.frozenColumnCount }
                      : {}),
                  },
                }
              : {}),
          },
          data: gridPayload.sheetData(sheet),
          tables: options.hasMaskedColumnProperties
            ? fakeTables.maskedTables(googleTables(sheet), fields)
            : googleTables(sheet),
          ...(includeConditionalFormats &&
          (sheet.conditionalFormats?.length ?? 0) > 0
            ? { conditionalFormats: sheet.conditionalFormats }
            : {}),
          ...(includeProtectedRanges && (sheet.protectedRanges?.length ?? 0) > 0
            ? { protectedRanges: sheet.protectedRanges }
            : {}),
        }),
      ),
    };
  }

  const service = {
    Spreadsheets: {
      get: (_spreadsheetId: string, params?: { fields?: string }) => {
        getCalls.push(params ?? {});
        return sheetsResponse({ kind: "get" }, params?.fields);
      },
      // eslint-disable-next-line style/parameter-shape -- a fake of Apps Script's Advanced Sheets service, whose signature it keeps.
      getByDataFilter: (
        resource: object,
        _spreadsheetId: string,
        params?: { fields?: string },
      ) => {
        getByDataFilterCalls.push(resource);
        return sheetsResponse(
          { kind: "getByDataFilter", filterRanges: filterRangesOf(resource) },
          params?.fields,
        );
      },
      batchUpdate: (
        resource: BatchUpdateRequest,
        _spreadsheetId: string,
      ): BatchUpdateResponse => {
        sentBatchCount++;
        options.beforeEachBatchUpdate?.();
        if (options.isDryRun) return {};
        const response = replayBatch(spreadsheet, resource.requests ?? []);
        options.afterEachBatchUpdate?.(spreadsheet);
        return response;
      },
    },
  };

  installRawSource(
    GoogleSheetsAPI.init({
      sheets: service,
      spreadsheetId: fakeSpreadsheetId,
      host: "appsScript",
      isDropdownStyleResetRefused: refusesDropdownStyleReset(
        options.dropdownStyleReset,
      ),
    }),
  );

  return {
    batchUpdateCount() {
      return sentBatchCount;
    },
    grid: gridView.build(spreadsheet),
    getByDataFilterCalls,
    getCalls,
    sheets: service,
  };
}

function filterRangesOf(resource: object): GridRange[] {
  const { dataFilters = [] } = resource as {
    dataFilters?: { gridRange?: GridRange }[];
  };
  return dataFilters.flatMap(({ gridRange }) =>
    gridRange === undefined ? [] : [gridRange],
  );
}

// Every kind the adapter sends, plus the raw-request kinds a chore reaches for.
const requestReplays = {
  ...cellReplays,
  ...dimensionReplays,
  ...rangeReplays,
  ...sheetReplays,
  ...tableReplays,
  ...ruleReplays,
} satisfies Record<ModeledRequestVerb, unknown>;

type ReplayedKind = keyof typeof requestReplays;
type RequestReplay = (spreadsheet: FakeSpreadsheet, body: unknown) => Response;

// Like the live API, a batch applies in order and all or nothing.
function replayBatch(
  spreadsheet: FakeSpreadsheet,
  requests: Request[],
): BatchUpdateResponse {
  const before = JSON.stringify(spreadsheet);
  try {
    return {
      replies: requests.map((request, index) =>
        replayRequest({ spreadsheet, request, index }),
      ),
    };
  } catch (error) {
    Object.assign(spreadsheet, JSON.parse(before));
    throw error;
  }
}

function replayRequest({
  spreadsheet,
  request,
  index,
}: {
  spreadsheet: FakeSpreadsheet;
  request: Request;
  index: number;
}): Response {
  const kinds = Obj.keys(request).filter((kind) => request[kind] !== undefined);
  const [kind] = kinds;
  if (kinds.length !== 1 || kind === undefined) {
    throw new Error(
      `A request names exactly one kind, not ${kinds.length}: ${kinds.join(", ")}.`,
    );
  }
  if (!isReplayedKind(kind)) {
    throw unreplayed(kind);
  }
  // Each replay takes its own kind's body, which the lookup can't express.
  const replay = requestReplays[kind] as RequestReplay;
  try {
    return replay(spreadsheet, request[kind]);
  } catch (error) {
    if (!(error instanceof FakeGoogleRefusal)) throw error;
    throw new Error(`Invalid requests[${index}].${kind}: ${error.message}`, {
      cause: error,
    });
  }
}

function isReplayedKind(kind: string): kind is ReplayedKind {
  return kind in requestReplays;
}

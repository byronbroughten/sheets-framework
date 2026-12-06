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

/** A single cell's value, in the same terms `CellRaw` reads/writes them.
 * `null` (or a short row) represents an empty cell. */
export type FakeCellValue = string | number | boolean | null;

/**
 * A cell's value plus the live facts `ColumnConfigsOperator
 * .fetchAndUpdateColumnConfig` reads off it (`CellRaw.isFormula`/
 * `numberFormatType`) — use this richer form instead of a bare
 * `FakeCellValue` wherever a test needs to mark a cell as a live formula or
 * give it a number format (e.g. `DATE`) distinguishable from a plain number.
 */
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
  /**
   * The exclusive bound of the Table's columns, defaulting to the widest
   * row in `rows`. Set it narrower to model the real payload's habit of
   * describing every grid column while the Table covers only some of them.
   */
  endColumnIndex?: number;
  /**
   * Where the Table's range starts, defaulting to `TableOrigin.expected()`,
   * where the framework creates Tables. Override either one to move the
   * Table within the header zone, or out of it.
   */
  startRowIndex?: number;
  startColumnIndex?: number;
  /**
   * The Table's name in Sheets. Omit to leave it unnamed in the payload,
   * which the adapter stores as "".
   */
  name?: string;
  /**
   * A column's live data-validation condition values (e.g. a value source
   * `["=List[Payment status]"]` or a list of items `["open", "closed"]`),
   * keyed by absolute column index — read by `ColumnConfigsOperator`'s
   * valueName detection (`ColumnProfileRaw.valueValidationStrings`). Omit
   * for a table with no validated columns.
   */
  columnValidationValues?: Record<number, string[]>;
  /**
   * A column's live data-validation condition type (e.g. `"BOOLEAN"`
   * from Insert > Checkbox), keyed by absolute column index. A BOOLEAN
   * rule typically has no `values`, so this is independent of
   * `columnValidationValues`.
   */
  columnValidationConditionTypes?: Record<number, string>;
  /**
   * A column's declared Sheets column type (e.g. `"CURRENCY"`, `"DATE"`,
   * `"BOOLEAN"`), keyed by absolute column index — read by
   * `ColumnProfileRaw.columnType`, which `ColumnConfigsOperator`'s
   * valueName derivation consults before falling back to the top-row
   * sample. Omit a column here to leave it untyped (Automatic), which is
   * what the real API reports for a column whose type was never set.
   * GET/replay convert this key to Google's table-relative `columnIndex`.
   */
  columnTypes?: Record<number, string>;
}

export interface FakeSheetProperties {
  sheetId: number;
  title: string;
  hidden?: boolean;
  tabColorStyle?: GoogleAppsScript.Sheets.Schema.ColorStyle;
  frozenRowCount?: number;
  frozenColumnCount?: number;
  /**
   * Row-major grid data, starting at row/column 0 — row indexes here are
   * literal sheet row indexes, so they must line up with
   * `tableLayout`'s row layout (row 0 is the columnId row, row 4 is
   * the first data row, etc.) for anything above 02_SpreadsheetRaw to
   * resolve columns/values correctly. Omit for a sheet whose cell content
   * doesn't matter to the test (sheet-properties-only fixtures still work
   * as before).
   */
  rows?: readonly (readonly FakeCell[])[];
  /**
   * The sheet's one Table, shorthand for `tables: [table]`. Required for any test that reads/appends
   * *data* rows on this sheet (`TableRaw`'s `workingRowIndexes`/
   * `appendDataRow` etc. read the Table's `dataRowCount`, which throws if no table was
   * ever integrated) — not needed for sheets only read via a head row
   * (e.g. a business sheet's header row). `endRowIndex` is the exclusive
   * bound of existing data rows and must be strictly past the first data
   * row; a replayed Table append grows it, as the live API does.
   */
  table?: FakeTable;
  tables?: readonly FakeTable[]; // Every Table on the sheet, in place of `table`; the filter hatch withholds them all.
  /**
   * The sheet's conditional format rules, in Sheets order. Returned by
   * `get` only, as live. Adds insert at the requested index and
   * deletes remove-and-renumber, so a later read sees the list a flush left.
   */
  conditionalFormats?: GoogleAppsScript.Sheets.Schema.ConditionalFormatRule[];
  /**
   * The sheet's protected ranges. Omitted from `getByDataFilter` and from
   * a `get` that does not ask for them; an empty list is omitted, like Google.
   */
  protectedRanges?: GoogleAppsScript.Sheets.Schema.ProtectedRange[];
  /**
   * Row indices that come back as a grid-data block describing every column
   * but carrying no `rowData` at all — the real API's shape, measured
   * against the live spreadsheet, for a row inside the grid whose every
   * cell lacks a value, a formula and an explicit number format. Contrast
   * a row present in `rows` with empty cells, which IS reported and so
   * puts those cells in the working view with an empty value. Use this to reproduce
   * bugs where code assumes a row it explicitly fetched came back with
   * cells in the response.
   */
  rowsWithNoGridData?: readonly number[];
  /**
   * Row indices that come back with no grid-data block at all, splitting
   * the grid into separate blocks — what the API really does for a row
   * past the populated grid, as opposed to a blank row inside it.
   */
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

/**
 * Builds a `FakeSheetProperties["rows"]` array from a sparse `{ rowIndex:
 * cells }` map, padding the gaps with empty rows so array position lines
 * up with literal sheet row index (row 0 is the columnId row, row 4 is
 * the first data row, per `tableLayout` — see `rows`' own doc).
 */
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
                    ...(sheet.frozenRowCount
                      ? { frozenRowCount: sheet.frozenRowCount }
                      : {}),
                    ...(sheet.frozenColumnCount
                      ? { frozenColumnCount: sheet.frozenColumnCount }
                      : {}),
                  },
                }
              : {}),
          },
          data: gridPayload.sheetData(sheet),
          tables: googleTables(sheet),
          ...(includeConditionalFormats && sheet.conditionalFormats?.length
            ? { conditionalFormats: sheet.conditionalFormats }
            : {}),
          ...(includeProtectedRanges && sheet.protectedRanges?.length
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
      refusesDropdownStyleReset: refusesDropdownStyleReset(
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
        replayRequest(spreadsheet, request, index),
      ),
    };
  } catch (error) {
    Object.assign(spreadsheet, JSON.parse(before));
    throw error;
  }
}

function replayRequest(
  spreadsheet: FakeSpreadsheet,
  request: Request,
  index: number,
): Response {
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
    throw new Error(`Invalid requests[${index}].${kind}: ${error.message}`);
  }
}

function isReplayedKind(kind: string): kind is ReplayedKind {
  return kind in requestReplays;
}

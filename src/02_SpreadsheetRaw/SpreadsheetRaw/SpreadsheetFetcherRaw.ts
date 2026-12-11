import { Val } from "@byronbroughten/utils/val";

import type {
  GridFetchOptions,
  GridFetchRange,
  SheetPropertiesFetchOptions,
  SheetSnapshot,
  SpreadsheetSnapshot,
} from "../../00_Source/RawSource/RawSource.ts";
import { SpreadsheetBaseRaw } from "../ClassBases/SpreadsheetBaseRaw.ts";
import { emptyStateRaw } from "../ClassTypes/emptyStateRaw.ts";
import type {
  SheetFetchQueueRaw,
  TableStateRaw,
} from "../ClassTypes/StateRaw.ts";
import { SpreadsheetRaw } from "../SpreadsheetRaw.ts";

export class SpreadsheetFetcherRaw extends SpreadsheetBaseRaw {
  get ss(): SpreadsheetRaw {
    return new SpreadsheetRaw(this.spreadsheetRawProps);
  }

  ensureAllSheetPropertiesAreFetched(): void {
    if (!this.spreadsheetStateRaw.hasFetchedAllSheetProperties) {
      this._fetchAndIntegrateAllSheetProperties();
    }
  }
  ensureTimeZoneIsFetched(): string {
    if (this.spreadsheetStateRaw.timeZone === undefined) {
      this._fetchTimeZone();
    }
    return Val.assert(this.spreadsheetStateRaw.timeZone, "timeZone");
  }
  fetchAllSheetProperties(options?: SheetPropertiesFetchOptions): {
    activeSheetGids: number[];
  } {
    this._fetchAndIntegrateAllSheetProperties(options);
    return { activeSheetGids: this.ss.activeSheetGids };
  }
  fetchAllGathered({
    shouldIncludeProgrammaticFacts = false,
  }: Partial<GridFetchOptions> = {}): void {
    this._fetchGatheredConditionalFormatRules();
    this._fetchGatheredEditProtections();
    this.spreadsheetStateRaw.usedTableIds = this._usedTableIds();
    // An empty dataFilters list would fetch the whole spreadsheet's grid data.
    if (this.fetcherGridRanges.length === 0) return;
    const data = this._withoutSheetsQueuedForDelete(
      this._fetchByGridRanges({ shouldIncludeProgrammaticFacts }),
    );
    // Before finalize, which clears the zone flags.
    this.spreadsheetStateRaw.fetchQueue.gridRanges = [];
    this._addDataToState(data);
    this._finalizeGatheredFetches();
  }
  // One sheet by GID without finalize, so a moved Table can wait for overlay.
  fetchSheetUsedGrid(sheetGid: number): void {
    const data = this._fetchByGridRanges({
      shouldIncludeProgrammaticFacts: false,
      gridRanges: [{ sheetId: sheetGid }],
    });
    const sheets = data.sheets.filter((sheet) => sheet.sheetGid === sheetGid);
    if (sheets.length === 0) {
      throw new Error(`Sheet gid ${sheetGid} was missing from the Sheets get.`);
    }
    this._removeTablesAbsentFrom(sheets);
    this._addDataToState({ ...data, sheets });
  }

  private _fetchTimeZone(): void {
    const timeZone = this.spreadsheetStateRaw.rawSource.fetchTimeZone();
    if (timeZone === null) {
      throw new Error(
        "The spreadsheet's properties.timeZone was absent from the Sheets get.",
      );
    }
    Logger.log(`Fetched the spreadsheet's time zone on its own: ${timeZone}.`);
    this.spreadsheetStateRaw.timeZone = timeZone;
  }
  private _fetchAndIntegrateAllSheetProperties(
    options?: SheetPropertiesFetchOptions,
  ): void {
    const data = this._withoutSheetsQueuedForDelete(
      this.spreadsheetStateRaw.rawSource.fetchSheetProperties(options),
    );
    this._removeTablesAbsentFrom(data.sheets);
    this._addDataToState(data);
    this.spreadsheetStateRaw.hasFetchedAllSheetProperties = true;
  }
  // A queued deleteSheet outlives a re-fetch, as every queued write does.
  private _withoutSheetsQueuedForDelete(
    snapshot: SpreadsheetSnapshot,
  ): SpreadsheetSnapshot {
    const sheets = snapshot.sheets.filter(
      ({ sheetGid }) => !this.sheetIsQueuedForDelete(sheetGid),
    );
    return { ...snapshot, sheets };
  }
  // Only a fetch covering the whole sheet lists every Table on it, so only it can tell one is gone.
  private _removeTablesAbsentFrom(sheets: SheetSnapshot[]): void {
    for (const sheet of sheets) {
      this.ss.sheet(sheet.sheetGid).removeTablesAbsentFrom(sheet.tables ?? []);
    }
  }
  // Backfills cells for every range fetched this cycle so a Sheets
  // response that omits empty cells (or whole blank rows) never leaves
  // them looking merely "not yet fetched" to callers.
  private _finalizeGatheredFetches(): void {
    for (const state of this.spreadsheetStateRaw.sheets.values()) {
      for (const tableState of state.tablesBeforePropertiesById.values()) {
        tableState.fetchQueue = emptyStateRaw.tableFetchQueue();
      }
      if (state.fetchQueue.shouldGatherHeaderZone) {
        state.working.hasFetchedHeaderZone = true;
      }
      state.fetchQueue.shouldGatherHeaderZone = false;
    }
    for (const tableId of this.spreadsheetStateRaw.tables.keys()) {
      this.ss.table(tableId).finalizeFetches();
    }
  }
  // A Table reached before its properties gathers under its ID on the sheet, so both count.
  private _usedTableIds(): Set<string> {
    const beforeProperties = Array.from(
      this.spreadsheetStateRaw.sheets.values(),
    ).flatMap((state) => Array.from(state.tablesBeforePropertiesById));
    return new Set(
      [...this.spreadsheetStateRaw.tables, ...beforeProperties]
        .filter(([, tableState]) => hasGatheredFetch(tableState))
        .map(([tableId]) => tableId),
    );
  }
  // isFormula/numberFormatType (from rowData.values.userEnteredValue/
  // effectiveFormat) and column validation values/declared types (from
  // tables.columnProperties) are read only by ColumnConfigsOperator's
  // programmatic value correction — every other caller only ever needs effectiveValue, so
  // those fields are left out of the default fetch to avoid fetching them
  // (and, for dataValidationRule, an unbounded list of validation values)
  // wastefully on every ordinary read.
  private _fetchByGridRanges({
    shouldIncludeProgrammaticFacts,
    gridRanges = this.fetcherGridRanges,
  }: {
    shouldIncludeProgrammaticFacts: boolean;
    gridRanges?: GridFetchRange[];
  }): SpreadsheetSnapshot {
    return this.spreadsheetStateRaw.rawSource.fetchGrid(gridRanges, {
      shouldIncludeProgrammaticFacts,
    });
  }
  private _fetchGatheredConditionalFormatRules(): void {
    const gatheringGids = this._gatheringGids(
      (fetchQueue) => fetchQueue.shouldGatherConditionalFormats,
    );
    if (gatheringGids.length === 0) return;
    for (const { sheetGid, rules } of this.spreadsheetStateRaw.rawSource
      .fetchConditionalFormatRules()
      .filter(({ sheetGid }) => gatheringGids.includes(sheetGid))) {
      this.ss.sheet(sheetGid).integrateConditionalFormatRules(rules);
    }
  }
  private _fetchGatheredEditProtections(): void {
    const gatheringGids = this._gatheringGids(
      (fetchQueue) => fetchQueue.shouldGatherEditProtections,
    );
    if (gatheringGids.length === 0) return;
    for (const { sheetGid, protections } of this.spreadsheetStateRaw.rawSource
      .fetchEditProtections()
      .filter(({ sheetGid }) => gatheringGids.includes(sheetGid))) {
      this.ss.sheet(sheetGid).integrateEditProtections(protections);
    }
  }
  private _gatheringGids(
    isGathering: (fetchQueue: SheetFetchQueueRaw) => boolean,
  ): number[] {
    return Array.from(this.sheetsStateRaw.entries())
      .filter(([, state]) => isGathering(state.fetchQueue))
      .map(([sheetGid]) => sheetGid);
  }
  private _addDataToState(snapshot: SpreadsheetSnapshot): void {
    if (snapshot.timeZone !== null) {
      this.spreadsheetStateRaw.timeZone = snapshot.timeZone;
    }
    for (const sheetSnapshot of snapshot.sheets) {
      this.ss.sheet(sheetSnapshot.sheetGid).integrateSnapshot(sheetSnapshot);
    }
  }
}

function hasGatheredFetch({ fetchQueue }: TableStateRaw): boolean {
  const { rows, columns, cells } = fetchQueue.toFinalize;
  return rows.size > 0 || columns.size > 0 || cells.size > 0;
}

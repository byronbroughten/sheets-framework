import { Arr } from "@byronbroughten/utils/arr";
import { Val } from "@byronbroughten/utils/val";

import type {
  ConditionalFormatRule,
  ModelableConditionalFormatRule,
} from "../00_Source/RawSource/ConditionalFormat.ts";
import type {
  EditProtection,
  EditProtectionContent,
  ProtectionGridRange,
  WholeSheetEditLockDeclaration,
  WholeSheetEditWarningDeclaration,
} from "../00_Source/RawSource/EditProtection.ts";
import type {
  GridRangeProps,
  SheetSnapshot,
  SheetTabProperties,
  TableSnapshot,
  UpdateTabPropertiesOperation,
} from "../00_Source/RawSource/RawSource.ts";
import {
  type SheetColIndex,
  SheetIndex,
  type SheetRowIndex,
} from "../00_Source/RawSource/SheetIndex.ts";
import { headerZone } from "../01_SpreadsheetSchema/headerZone.ts";
import { SheetBaseRaw, type SheetRawProps } from "./ClassBases/SheetBaseRaw.ts";
import {
  columnPropertiesKeptThrough,
  hasQueuedWrites,
  integrateColumnProperties,
  sheetLabel,
  tableIdsOnSheet,
  tableOnSheetLabel,
  tableStateOf,
} from "./ClassBases/TableBaseRaw.ts";
import { rowIndexesStaleMessage } from "./ClassBases/TableCommonRaw.ts";
import { emptyStateRaw } from "./ClassTypes/emptyStateRaw.ts";
import type { TableStateRaw } from "./ClassTypes/StateRaw.ts";
import { SheetConditionalFormatsRaw } from "./SheetRaw/SheetConditionalFormatsRaw.ts";
import { SheetEditProtectionsRaw } from "./SheetRaw/SheetEditProtectionsRaw.ts";
import { TableRaw } from "./TableRaw.ts";

export class SheetRaw extends SheetBaseRaw {
  constructor(props: SheetRawProps) {
    super(props);
    this._ensureSheetState();
  }

  get hasGatheredFetch(): boolean {
    const { fetchQueue } = this.sheetState;
    return (
      fetchQueue.shouldGatherConditionalFormats ||
      fetchQueue.shouldGatherEditProtections
    );
  }
  // Kept past the fetch, so a check run after it can still read the zone's rows.
  get hasFetchedHeaderZone(): boolean {
    return this.sheetState.working.hasFetchedHeaderZone;
  }
  get title(): string {
    const title = this.sheetState.working.title;
    if (title === undefined) {
      throw new Error(
        `Sheet title is null for sheetGid ${this.sheetGid}. Ensure that the sheet properties have been fetched.`,
      );
    }
    return title;
  }
  get label(): string {
    return sheetLabel(this.sheetState.working.title, this.sheetGid);
  }
  // Raw keeps the sheets in tab order: the first fetch's, then each queued move's.
  get index(): number {
    return Array.from(this.spreadsheetStateRaw.sheets.keys()).indexOf(
      this.sheetGid,
    );
  }
  get rowCount(): number {
    return Val.assert(
      this.sheetState.working.rowCount,
      `${this.label}'s row count`,
    );
  }
  // The grid's size as fetched, before this flush's growth raised the working count.
  get rowCountBeforeFlush(): number {
    return this.rowCount - this.sheetState.writeQueue.appendedRowCount;
  }
  get columnCount(): number {
    return Val.assert(
      this.sheetState.working.columnCount,
      `${this.label}'s column count`,
    );
  }
  get tabProperties(): SheetTabProperties {
    return Val.assert(
      this.sheetState.working.tabProperties,
      `${this.label}'s tab properties`,
    );
  }
  get wholeSheetGridRange(): ProtectionGridRange {
    return { sheetId: this.sheetGid };
  }
  // Every Table fetched onto the sheet, managed or not.
  get tableIds(): string[] {
    return tableIdsOnSheet(this.tablesStateRaw, this.sheetGid);
  }
  get hasQueuedTableColumnWrites(): boolean {
    return this.tableIds.some(
      (tableId) => this.table(tableId).hasQueuedColumnWrites,
    );
  }
  // The exclusive end column of the rightmost Table fetched onto the sheet; a queued column write moves it at the flush.
  get rightmostTableEndColIndex(): number | undefined {
    return Arr.max(
      this.tableIds.map((tableId) => {
        const table = this.table(tableId);
        return table.startColumnIndex + table.columnCount;
      }),
    );
  }

  // Brings every Table on the sheet without counting any of them as used.
  gatherFetchHeaderZone(): this {
    const { fetchQueue } = this.sheetState;
    if (fetchQueue.shouldGatherHeaderZone) return this;
    fetchQueue.shouldGatherHeaderZone = true;
    this.spreadsheetStateRaw.fetchQueue.gridRanges.push({
      sheetId: this.sheetGid,
      startRowIndex: SheetIndex.row(0),
      endRowIndex: headerZone.endRowIndex,
    });
    return this;
  }
  updateTitle(title: string): this {
    this.writeOperations.renameSheet.push({
      kind: "renameSheet",
      sheetId: this.sheetGid,
      title,
    });
    this.sheetState.working.title = title;
    return this;
  }
  // Out of the working view at once, so the tab and its Tables refuse any write queued after.
  queueDelete(): this {
    this._assertNoTableWritesQueued();
    this.writeOperations.deleteSheet.push({
      kind: "deleteSheet",
      sheetId: this.sheetGid,
      tableIds: this.tableIds,
    });
    this._dropFromWorkingView();
    return this;
  }
  // Addressed on the sheet, so a column write queued before it could move another column under it.
  hideColumn(columnIndex: SheetColIndex): this {
    if (this.hasQueuedTableColumnWrites) {
      throw new Error(
        `Column hide refused: a Table on ${this.label} has queued column writes, which could move another column into its place; flush them first.`,
      );
    }
    this.writeOperations.hideSheetColumn.push({
      kind: "hideSheetColumn",
      sheetId: this.sheetGid,
      columnIndex,
    });
    return this;
  }
  updateTabProperties(properties: Partial<SheetTabProperties>): this {
    this._queueTabProperties(properties);
    this.sheetState.working.tabProperties = {
      ...this.tabProperties,
      ...properties,
    };
    return this;
  }
  // Google counts the index before the move, so the target's own index lands this tab just before it.
  moveBefore(target: SheetRaw): this {
    this._queueTabProperties({ index: target.index });
    this._placeBefore(target.sheetGid);
    return this;
  }
  queueGridRowsThrough(endRowIndex: SheetRowIndex): void {
    const { rowCount } = this;
    if (endRowIndex <= rowCount) return;
    const addedRowCount = endRowIndex - rowCount;
    // Before the count rises, so each Table is judged against the last row it ended on.
    for (const tableId of this.tableIds) {
      this.table(tableId).growWithGridEdge(addedRowCount);
    }
    this.sheetState.writeQueue.appendedRowCount += addedRowCount;
    this.sheetState.working.rowCount = endRowIndex;
  }
  queueGridColumnsThrough(endColumnIndex: SheetColIndex): void {
    const { columnCount } = this;
    if (endColumnIndex <= columnCount) return;
    this.sheetState.writeQueue.appendedColumnCount +=
      endColumnIndex - columnCount;
    this.sheetState.working.columnCount = endColumnIndex;
  }
  // A range with row coordinates can cover any of the sheet's Tables, so none may have moved rows.
  assertRowIndexesNotStale(): void {
    const stale = this.tableStates.find(
      (tableState) => tableState.properties?.hasStaleRowIndexes === true,
    );
    if (stale?.properties === undefined) return;
    throw new Error(
      rowIndexesStaleMessage(
        tableOnSheetLabel({
          name: stale.properties.name,
          onSheet: this.label,
        }),
      ),
    );
  }
  gatherFetchConditionalFormatRules(): this {
    this.conditionalFormats.gatherFetchConditionalFormatRules();
    return this;
  }
  conditionalFormatRules(): ConditionalFormatRule[] {
    return this.conditionalFormats.conditionalFormatRules();
  }
  hasPendingConditionalFormatRule(
    rule: ModelableConditionalFormatRule,
    queuedOnTable: ModelableConditionalFormatRule[],
  ): boolean {
    return this.conditionalFormats.hasPendingConditionalFormatRule(
      rule,
      queuedOnTable,
    );
  }
  updateConditionalFormatRule(
    index: number,
    rule: ModelableConditionalFormatRule,
  ): this {
    this.conditionalFormats.updateConditionalFormatRule(index, rule);
    return this;
  }
  updateConditionalFormatRuleReindexed(
    index: number,
    rule: ModelableConditionalFormatRule,
  ): this {
    this.conditionalFormats.updateConditionalFormatRuleReindexed(index, rule);
    return this;
  }
  addConditionalFormatRuleFirst(rule: ModelableConditionalFormatRule): this {
    this.conditionalFormats.addConditionalFormatRuleFirst(rule);
    return this;
  }
  removeConditionalFormatRulesAt(range: GridRangeProps): this {
    this.conditionalFormats.removeConditionalFormatRulesAt(range);
    return this;
  }
  removeConditionalFormatRule(rule: ConditionalFormatRule): this {
    this.conditionalFormats.removeConditionalFormatRule(rule);
    return this;
  }
  removeConditionalFormatRuleByIndex(index: number): this {
    this.conditionalFormats.removeConditionalFormatRuleByIndex(index);
    return this;
  }
  markConditionalFormatIndexesStale(): void {
    this.conditionalFormats.markConditionalFormatIndexesStale();
  }
  assertConditionalFormatIndexesNotStale(): void {
    this.conditionalFormats.assertConditionalFormatIndexesNotStale();
  }
  integrateConditionalFormatRules(rules: ConditionalFormatRule[]): void {
    this.conditionalFormats.integrateConditionalFormatRules(rules);
  }
  gatherFetchEditProtections(): this {
    this.protections.gatherFetchEditProtections();
    return this;
  }
  editProtections(): EditProtection[] {
    return this.protections.editProtections();
  }
  addEditWarningWholeSheet(
    declaration: WholeSheetEditWarningDeclaration = {},
  ): this {
    this.protections.addEditWarningWholeSheet(declaration);
    return this;
  }
  addEditLockWholeSheet(declaration: WholeSheetEditLockDeclaration = {}): this {
    this.protections.addEditLockWholeSheet(declaration);
    return this;
  }
  hasPendingEditProtection(
    protection: EditProtectionContent,
    queuedOnTable: EditProtectionContent[],
  ): boolean {
    return this.protections.hasPendingEditProtection(protection, queuedOnTable);
  }
  removeEditProtectionsAt(range: ProtectionGridRange): this {
    this.protections.removeEditProtectionsAt(range);
    return this;
  }
  removeEditProtection(protection: EditProtection): this {
    this.protections.removeEditProtection(protection);
    return this;
  }
  removeEditProtectionByDescription(description: string): this {
    this.protections.removeEditProtectionByDescription(description);
    return this;
  }
  removeEditProtectionById(protectionId: number): this {
    this.protections.removeEditProtectionById(protectionId);
    return this;
  }
  markEditProtectionsStale(): void {
    this.protections.markEditProtectionsStale();
  }
  assertEditProtectionsNotStale(): void {
    this.protections.assertEditProtectionsNotStale();
  }
  integrateEditProtections(protections: EditProtection[]): void {
    this.protections.integrateEditProtections(protections);
  }
  // A GID reaches the sheet, and the sheet reaches a Table by its ID, before its properties arrive too.
  table(tableId: string): TableRaw {
    return new TableRaw({
      ...this.spreadsheetRawProps,
      tableId,
      sheetGid: this.sheetGid,
    });
  }
  tablesCoveringColumn(columnIndex: SheetColIndex): TableRaw[] {
    return this.tableIds
      .map((tableId) => this.table(tableId))
      .filter((table) => table.coversSheetColumn(columnIndex));
  }
  // Row indexes only actually shift once the deletes have been sent, and a Table below the deleted rows shifts with them.
  markRowIndexesStale(): void {
    for (const tableId of this.tableIds) {
      this.table(tableId).markRowIndexesStale();
    }
  }
  integrateSnapshot(sheet: SheetSnapshot): void {
    this._integrateSheetProperties(sheet);
    for (const tableId of this.tableIds) {
      this.table(tableId).integrateGridBlocks(sheet.gridBlocks ?? []);
    }
    if (sheet.conditionalFormats !== undefined) {
      this.integrateConditionalFormatRules(sheet.conditionalFormats);
    }
  }
  removeTablesAbsentFrom(tables: TableSnapshot[]): void {
    const liveTableIds = tables.map(({ tableId }) => tableId);
    for (const tableId of this.tableIds.filter(
      (tableId) => !liveTableIds.includes(tableId),
    )) {
      this._removeAbsentTable(tableId);
    }
  }

  private get conditionalFormats(): SheetConditionalFormatsRaw {
    return new SheetConditionalFormatsRaw(this.sheetRawProps);
  }
  private get protections(): SheetEditProtectionsRaw {
    return new SheetEditProtectionsRaw(this.sheetRawProps);
  }
  // A queued write must never vanish with its Table, as when one goes absent on a re-fetch.
  private _assertNoTableWritesQueued(): void {
    const isQueued = this.tableStates.some(({ writeQueue }) =>
      hasQueuedWrites(writeQueue),
    );
    if (!isQueued) return;
    throw new Error(
      `Delete refused: a Table on ${this.label} has queued writes, which the deleted tab would lose; flush or discard them first.`,
    );
  }
  private _dropFromWorkingView(): void {
    for (const tableId of this.tableIds) this.tablesStateRaw.delete(tableId);
    this.sheetsStateRaw.delete(this.sheetGid);
    const { fetchQueue } = this.spreadsheetStateRaw;
    fetchQueue.gridRanges = fetchQueue.gridRanges.filter(
      ({ sheetId }) => sheetId !== this.sheetGid,
    );
  }
  private _queueTabProperties(
    properties: UpdateTabPropertiesOperation["properties"],
  ): void {
    this.writeOperations.updateTabProperties.push({
      kind: "updateTabProperties",
      sheetId: this.sheetGid,
      properties,
    });
  }
  // So a later move in the same batch counts from where this one leaves the tabs.
  private _placeBefore(targetGid: number): void {
    const { sheets } = this.spreadsheetStateRaw;
    const sheetState = this.sheetState;
    const others = Array.from(sheets).filter(
      ([sheetGid]) => sheetGid !== this.sheetGid,
    );
    const targetAt = others.findIndex(([sheetGid]) => sheetGid === targetGid);
    others.splice(targetAt, 0, [this.sheetGid, sheetState]);
    sheets.clear();
    for (const [sheetGid, state] of others) sheets.set(sheetGid, state);
  }
  private get tableStates(): TableStateRaw[] {
    const onSheet = this.tableIds.map((tableId) =>
      tableStateOf(this.tablesStateRaw, tableId),
    );
    return [...onSheet, ...this.sheetState.tablesBeforePropertiesById.values()];
  }
  // A queued write must never vanish with its Table, so it stops the run instead.
  private _removeAbsentTable(tableId: string): void {
    const { writeQueue } = tableStateOf(this.tablesStateRaw, tableId);
    if (hasQueuedWrites(writeQueue)) {
      throw new Error(
        `Table ${tableId} is no longer on ${this.label}, but it has queued writes; refetch before queuing writes to it.`,
      );
    }
    this.tablesStateRaw.delete(tableId);
  }
  private _integrateSheetProperties(sheet: SheetSnapshot): void {
    if (typeof sheet.title === "string" && sheet.title !== "") {
      this.sheetState.working.title = sheet.title;
    }
    if (sheet.rowCount !== undefined) {
      this.sheetState.working.rowCount = sheet.rowCount;
    }
    if (sheet.columnCount !== undefined) {
      this.sheetState.working.columnCount = sheet.columnCount;
    }
    this.sheetState.working.tabProperties = sheet.tabProperties;
    if (sheet.tables !== undefined) {
      this._integrateTables(sheet.tables);
    }
    this._integrateQueuedSheetProperties();
  }
  // A grid fetch returns only the Tables its ranges overlap, so a Table it leaves out stays.
  private _integrateTables(tables: TableSnapshot[]): void {
    for (const table of tables) {
      const tableState =
        this.tablesStateRaw.get(table.tableId) ??
        this._takeTableBeforePropertiesById(table.tableId) ??
        emptyStateRaw.tableState(this.sheetGid);
      tableState.sheetGid = this.sheetGid;
      const columnProperties = columnPropertiesKeptThrough({
        held: tableState.properties?.columnProperties ?? [],
        fetched: table.columnProperties,
      });
      tableState.properties = {
        tableId: table.tableId,
        name: table.name,
        startRowIndex: table.startRowIndex,
        endRowIndex: table.endRowIndex,
        startColumnIndex: table.startColumnIndex,
        endColumnIndex: table.endColumnIndex,
        columnProperties,
        hasStaleRowIndexes: tableState.properties?.hasStaleRowIndexes ?? false,
      };
      integrateColumnProperties(tableState, { ...table, columnProperties });
      this.tablesStateRaw.set(table.tableId, tableState);
    }
  }
  private _takeTableBeforePropertiesById(
    tableId: string,
  ): TableStateRaw | undefined {
    const { tablesBeforePropertiesById } = this.sheetState;
    const tableState = tablesBeforePropertiesById.get(tableId);
    tablesBeforePropertiesById.delete(tableId);
    return tableState;
  }
  // Queued properties outlive a re-fetch until the flush sends them.
  private _integrateQueuedSheetProperties(): void {
    for (const { sheetId, title } of this.writeOperations.renameSheet) {
      if (sheetId === this.sheetGid) this.sheetState.working.title = title;
    }
    for (const { tableId, name } of this.writeOperations.renameTable) {
      this._updateWorkingTableName({ tableId, name });
    }
  }
}

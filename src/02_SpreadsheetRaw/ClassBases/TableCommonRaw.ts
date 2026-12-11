import { Arr } from "@byronbroughten/utils/arr";
import { Obj } from "@byronbroughten/utils/obj";

import type {
  BoundedGridRange,
  DeleteTableRowsOperation,
  TableColumnSnapshot,
} from "../../00_Source/RawSource/RawSource.ts";
import {
  type SheetColIndex,
  SheetIndex,
  type SheetRowIndex,
} from "../../00_Source/RawSource/SheetIndex.ts";
import { headRows } from "../../01_SpreadsheetSchema/headRows.ts";
import type { TableOrigin } from "../../01_SpreadsheetSchema/TableOrigin.ts";
import type { SheetGridRangeProps } from "../ClassTypes/AccessorsRaw.ts";
import { emptyStateRaw } from "../ClassTypes/emptyStateRaw.ts";
import type {
  AppendTableRows,
  CellFill,
  ChangeTableColumns,
  ColumnFill,
  InsertTableEndColumns,
  TableColumnChangeOperation,
  TablePropertiesRaw,
  TableWriteProps,
  TableWriteQueueRaw,
  TableWrites,
} from "../ClassTypes/StateRaw.ts";
import type { SpreadsheetRaw } from "../SpreadsheetRaw.ts";
import { originOf, TableBaseRaw, tableOnSheetLabel } from "./TableBaseRaw.ts";

export const columnCountChange = {
  insertRange: 1,
  deleteRange: -1,
  cutPaste: 0,
} as const satisfies Record<TableColumnChangeOperation["kind"], 1 | -1 | 0>;

interface SignedColumnBand {
  range: BoundedGridRange;
  sign: 1 | -1 | 0;
}

// Not on TableBaseRaw: the row and column base classes hang off that.
export abstract class TableCommonRaw extends TableBaseRaw {
  // Abstract: importing SpreadsheetRaw here would close an init-time cycle.
  abstract get ss(): SpreadsheetRaw;
  get tableId(): string {
    return this._knownTableProperties().tableId;
  }
  get name(): string {
    return this._knownTableProperties().name;
  }
  get origin(): TableOrigin {
    return originOf(this._workingTableProperties());
  }
  get startRowIndex(): SheetRowIndex {
    return this._workingTableProperties().startRowIndex;
  }
  get startColumnIndex(): SheetColIndex {
    return this._workingTableProperties().startColumnIndex;
  }
  get isHeaderOnly(): boolean {
    const { startRowIndex, endRowIndex } = this._knownTableProperties();
    return endRowIndex <= startRowIndex + 1;
  }
  get tableLabel(): string {
    return tableOnSheetLabel({ name: this.name, onSheet: this.sheetLabel });
  }
  get headerOnlyFix(): string {
    return `${this.tableLabel} has only its header: add a row below it holding its formulas.`;
  }
  get dataRowCount(): number {
    this.assertRowIndexesNotStale();
    const { startRowIndex, endRowIndex } = this._workingTableProperties();
    return endRowIndex - startRowIndex - 1;
  }
  // No stale check: the regen reads rule records after its own flush, and accepts that a prune leaves a config Table's stale.
  get endRowIndex(): SheetRowIndex {
    return this._knownTableProperties().endRowIndex;
  }
  get columnCount(): number {
    const { startColumnIndex, endColumnIndex } = this._workingTableProperties();
    return endColumnIndex - startColumnIndex;
  }
  get columnProperties(): TableColumnSnapshot[] {
    return this._workingTableProperties().columnProperties;
  }
  get hasStaleRowIndexes(): boolean {
    return this.tableProperties?.hasStaleRowIndexes === true;
  }
  get fullTableColIndexes(): number[] {
    return Arr.indexesFromUntil({ from: 0, until: this.columnCount });
  }
  get writes(): TableWrites {
    return this.tableState.writeQueue.table;
  }
  get rowWrites(): TableWriteQueueRaw["rows"] {
    return this.tableState.writeQueue.rows;
  }

  headRowsOverlapFix(other: TableCommonRaw): string {
    const { origin } = this;
    const rows = `${origin.rowNumber(headRows.topIndex)}–${origin.rowNumber(headRows.lastAboveHeaderIndex)}`;
    return `Table "${this.name}" on sheet "${this.sheetTitle}" has head rows in rows ${rows} that sit on Table "${other.name}". Move "${this.name}" so that ${headRows.aboveHeaderLabel} sit clear of "${other.name}".`;
  }
  _setWorkingColumnProperties(columnProperties: TableColumnSnapshot[]): void {
    this._workingTableProperties().columnProperties = columnProperties;
  }
  growDataRowCount(): void {
    this.assertRowIndexesNotStale();
    const properties = this._workingTableProperties();
    properties.endRowIndex = SheetIndex.row(properties.endRowIndex + 1);
  }
  growColumnCount(addedCount: number): void {
    const properties = this._workingTableProperties();
    properties.endColumnIndex = SheetIndex.col(
      properties.endColumnIndex + addedCount,
    );
  }
  rowShiftFrom(growths: AppendTableRows[]): number {
    const tableRange = this._tableRange;
    if (tableRange === undefined) return 0;
    return rowShiftFrom(growths, tableRange);
  }
  shiftRowsDown(rowCount: number): void {
    const properties = this._knownTableProperties();
    properties.startRowIndex = SheetIndex.row(
      properties.startRowIndex + rowCount,
    );
    properties.endRowIndex = SheetIndex.row(properties.endRowIndex + rowCount);
  }
  rowPullFrom(deletes: DeleteTableRowsOperation[]): number {
    const tableRange = this._tableRange;
    if (tableRange === undefined) return 0;
    return rowCountAbove(
      deletes.map(({ range }) => range),
      tableRange,
    );
  }
  shiftRowsUp(rowCount: number): void {
    this.shiftRowsDown(-rowCount);
  }
  columnShiftFrom(inserts: InsertTableEndColumns[]): number {
    return this._columnShiftFromBands(
      inserts.map(({ newColumns }) => ({ range: newColumns, sign: 1 })),
    );
  }
  // Negative when the deletes outnumber the inserts; a Table's own changes leave its start alone.
  columnShiftFromChanges(changes: ChangeTableColumns[]): number {
    return this._columnShiftFromBands(
      changes
        .filter(({ tableId }) => tableId !== this.tableId)
        .flatMap(({ operations }) => operations)
        .map((operation) => ({
          range: "range" in operation ? operation.range : operation.source,
          sign: columnCountChange[operation.kind],
        })),
    );
  }
  // Google sees a Table's range but not its head rows, so it lets this split through.
  isSplitBy(band: BoundedGridRange): boolean {
    const properties = this.tableProperties;
    if (properties === undefined || band.sheetId !== this.sheetGid) {
      return false;
    }
    const range = headAndTableRange(properties);
    return isPushedRightBy(band, range) && !fitsWithinRowsOf(range, band);
  }
  coversSheetColumn(columnIndex: SheetColIndex): boolean {
    const { startColumnIndex, endColumnIndex } = this._knownTableProperties();
    return startColumnIndex <= columnIndex && columnIndex < endColumnIndex;
  }
  // Google sees only the other Table's range, so it lets this overlap through.
  headRowsSitOn(other: TableCommonRaw): boolean {
    return (
      this.sheetGid === other.sheetGid &&
      rangesOverlap({
        range: headRowsRange(this._knownTableProperties()),
        other: other._knownTableProperties(),
      })
    );
  }
  shiftColumnsRight(columnCount: number): void {
    const properties = this._knownTableProperties();
    properties.startColumnIndex = SheetIndex.col(
      properties.startColumnIndex + columnCount,
    );
    properties.endColumnIndex = SheetIndex.col(
      properties.endColumnIndex + columnCount,
    );
  }
  markRowIndexesStale(): void {
    this._knownTableProperties().hasStaleRowIndexes = true;
  }
  clearRowIndexStale(): void {
    this._workingTableProperties().hasStaleRowIndexes = false;
  }
  // The sent list is now the Table's, and what was fetched no longer is.
  markColumnPropertiesStale(): void {
    this._workingTableProperties().columnProperties = [];
  }
  assertTableIsKnown(): void {
    this._workingTableProperties();
  }
  assertRowIndexesNotStale(): void {
    if (!this._workingTableProperties().hasStaleRowIndexes) return;
    throw new Error(rowIndexesStaleMessage(this.tableLabel));
  }
  // Every gathered write converts its rows here; unlike the queue-time assert, it allows a header-only Table.
  originAtGathering(): TableOrigin {
    if (this.hasStaleRowIndexes) {
      throw new Error(rowIndexesStaleMessage(this.tableLabel));
    }
    // No position is recorded, so an unfetched Table has none to aim at.
    this._knownTableProperties();
    return this.tableOrigin();
  }
  // The table's own range, not the layout's: no table means no table columns.
  isTableColIndex(colIndex: number): boolean {
    if (this.tableProperties === undefined) return false;
    return colIndex >= 0 && colIndex < this.columnCount;
  }
  gatherFetchRange(gr: SheetGridRangeProps): this {
    this.spreadsheetStateRaw.fetchQueue.gridRanges.push({
      sheetId: this.sheetGid,
      ...gr,
    });
    return this;
  }
  gatherFetchRanges(props: SheetGridRangeProps[]): this {
    for (const prop of props) this.gatherFetchRange(prop);
    return this;
  }
  // A full row is the Table's columns; before the Table is known, all columns from where the layout expects it.
  fullRowFetchRange(rowIndex: number): SheetGridRangeProps {
    const origin = this.tableOrigin();
    const range = {
      startRowIndex: origin.sheetRowIndex(rowIndex),
      endRowIndex: origin.sheetRowIndex(rowIndex + 1),
      startColumnIndex: origin.sheetColIndex(0),
    };
    const properties = this.tableProperties;
    if (properties === undefined) return range;
    return { ...range, endColumnIndex: properties.endColumnIndex };
  }
  // A full column runs from the column ID row, the topmost head row, to the Table's last row.
  fullColumnFetchRange(colIndex: number): SheetGridRangeProps {
    const origin = this.tableOrigin();
    const range = {
      startRowIndex: origin.sheetRowIndex(this.schema.colIdRowIndex),
      startColumnIndex: origin.sheetColIndex(colIndex),
      endColumnIndex: origin.sheetColIndex(colIndex + 1),
    };
    const properties = this.tableProperties;
    if (properties === undefined) return range;
    return { ...range, endRowIndex: properties.endRowIndex };
  }
  // A column's body rows in A1 on its tab, as a reference to them reads.
  columnBodyA1(colIndex: number): string {
    const origin = this.tableOrigin();
    const bodyRows = this.schema.gridRangeA1({
      sheetId: this.sheetGid,
      startRowIndex: origin.sheetRowIndex(this.schema.tableHeaderRowIndex + 1),
      endRowIndex: this.endRowIndex,
      startColumnIndex: origin.sheetColIndex(colIndex),
      endColumnIndex: origin.sheetColIndex(colIndex + 1),
    });
    return `${this.sheetTitle}!${bodyRows}`;
  }
  queueTableWrite(props: TableWriteProps): this {
    const writes = this.writes;
    switch (props.action) {
      case "sort":
        writes.sort = {
          colIndexToSortBy: props.colIndexToSortBy,
          sortOrder: props.sortOrder,
        };
        return this;
      case "insertTableEndColumn":
        writes.insertTableEndColumnCount++;
        return this;
      case "insertColumn":
        writes.columnChanges.push({
          kind: "insertColumn",
          colIndex: props.colIndex,
          headCells: props.headCells,
        });
        return this;
      case "deleteColumn":
        writes.columnChanges.push({
          kind: "deleteColumn",
          colIndex: props.colIndex,
        });
        return this;
      case "moveColumns":
        writes.columnChanges.push({
          ...Obj.strictOmit(props, "action"),
          kind: "moveColumns",
        });
        return this;
      case "fillColumn": {
        const fill = Obj.strictOmit(props, "action");
        this._eraseCellFieldsUnder(fill);
        writes.fillColumns.push(fill);
        return this;
      }
      case "findReplace":
        writes.findReplaces.push(Obj.strictOmit(props, "action"));
        return this;
      case "updateColumnType":
        writes.columnTypes.set(props.colIndex, props.columnType);
        return this;
      case "addCheckboxValidation":
        writes.checkboxCells.push(Obj.strictOmit(props, "action"));
        return this;
      case "copyAppendedFormulas":
        for (const colIndex of props.colIndexes) {
          writes.appendedFormulaColIndexes.add(colIndex);
        }
        return this;
      case "addConditionalFormatRule":
        writes.conditionalFormatRules.push(Obj.strictOmit(props, "action"));
        return this;
      case "addEditProtection":
        writes.editProtections.push(Obj.strictOmit(props, "action"));
        return this;
      case "deleteTable":
        writes.shouldDeleteTable = true;
        return this;
    }
    throw new Error(
      `Invalid action: ${(props as TableWriteProps).action}. Must be one of "sort", "insertTableEndColumn", "insertColumn", "deleteColumn", "fillColumn", "findReplace", "updateColumnType", "addCheckboxValidation", "addConditionalFormatRule", "addEditProtection" or "deleteTable".`,
    );
  }
  // The flusher's step once it has gathered this Table's queue into operations.
  _clearWriteQueue(): void {
    this.tableState.writeQueue.table = emptyStateRaw.tableWrites();
    this.tableState.writeQueue.rows = new Map();
  }

  // Column fills are sent before cell writes, so a later column fill wins by erasing what it covers.
  private _eraseCellFieldsUnder(fill: ColumnFill): void {
    for (const [rowIndex, rowWrites] of this.tableState.writeQueue.rows) {
      if (rowIndex < fill.startRowIndex || rowIndex >= fill.endRowIndex) {
        continue;
      }
      const cellFill = rowWrites.fillCells.get(fill.colIndex);
      if (cellFill === undefined) continue;
      const fieldsLeft = cellFieldsLeftUnder(fill, cellFill);
      if (Object.keys(fieldsLeft).length === 0) {
        rowWrites.fillCells.delete(fill.colIndex);
      } else {
        rowWrites.fillCells.set(fill.colIndex, fieldsLeft);
      }
    }
  }
  private get _tableRange(): BoundedGridRange | undefined {
    const properties = this.tableProperties;
    if (properties === undefined) return undefined;
    return { ...properties, sheetId: this.sheetGid };
  }
  private _columnShiftFromBands(bands: SignedColumnBand[]): number {
    const properties = this.tableProperties;
    if (properties === undefined) return 0;
    return bands
      .filter(({ range }) => range.sheetId === this.sheetGid)
      .filter(({ range }) =>
        isPushedRightBy(range, headAndTableRange(properties)),
      )
      .reduce(
        (columnCount, { range, sign }) =>
          columnCount + sign * (range.endColumnIndex - range.startColumnIndex),
        0,
      );
  }
  private _knownTableProperties(): TablePropertiesRaw {
    const properties = this.tableProperties;
    if (properties === undefined) {
      throw new Error(
        `Table is unknown for sheetGid ${this.sheetGid}. Ensure that the sheet properties have been fetched.`,
      );
    }
    return properties;
  }
  // A Table met with only its header has no row to work in.
  private _workingTableProperties(): TablePropertiesRaw {
    if (this.isHeaderOnly) throw new Error(this.headerOnlyFix);
    return this._knownTableProperties();
  }
}

// Also measures a Table the app doesn't know, from a fresh fetch.
export function rowShiftFrom(
  growths: AppendTableRows[],
  tableRange: BoundedGridRange,
): number {
  return rowCountAbove(
    growths.map(({ newRows }) => newRows),
    tableRange,
  );
}

function rowCountAbove(
  rowBands: BoundedGridRange[],
  tableRange: BoundedGridRange,
): number {
  return rowBands
    .filter((rows) => rows.sheetId === tableRange.sheetId)
    .filter((rows) => isShiftedVerticallyBy({ rows, tableRange }))
    .reduce(
      (rowCount, rows) => rowCount + rows.endRowIndex - rows.startRowIndex,
      0,
    );
}

function isShiftedVerticallyBy({
  rows,
  tableRange,
}: {
  rows: BoundedGridRange;
  tableRange: BoundedGridRange;
}): boolean {
  return (
    tableRange.startRowIndex >= rows.startRowIndex &&
    tableRange.startColumnIndex < rows.endColumnIndex &&
    rows.startColumnIndex < tableRange.endColumnIndex
  );
}

function isPushedRightBy(
  newColumns: BoundedGridRange,
  properties: TablePropertiesRaw,
): boolean {
  return (
    properties.startColumnIndex >= newColumns.startColumnIndex &&
    properties.startRowIndex < newColumns.endRowIndex &&
    newColumns.startRowIndex < properties.endRowIndex
  );
}

function headAndTableRange(properties: TablePropertiesRaw): TablePropertiesRaw {
  return {
    ...properties,
    startRowIndex: originOf(properties).topHeadSheetRowIndex,
  };
}

function headRowsRange(properties: TablePropertiesRaw): TablePropertiesRaw {
  return {
    ...headAndTableRange(properties),
    endRowIndex: properties.startRowIndex,
  };
}

function rangesOverlap({
  range,
  other,
}: {
  range: TablePropertiesRaw;
  other: TablePropertiesRaw;
}): boolean {
  return (
    range.startRowIndex < other.endRowIndex &&
    other.startRowIndex < range.endRowIndex &&
    range.startColumnIndex < other.endColumnIndex &&
    other.startColumnIndex < range.endColumnIndex
  );
}

function fitsWithinRowsOf(
  properties: TablePropertiesRaw,
  band: BoundedGridRange,
): boolean {
  return (
    properties.startRowIndex >= band.startRowIndex &&
    properties.endRowIndex <= band.endRowIndex
  );
}

export function rowIndexesStaleMessage(tableLabel: string): string {
  return `Row indexes are stale for ${tableLabel}: a flush has moved its rows, so it needs a refetch, in a new run, before another row write.`;
}

function cellFieldsLeftUnder(fill: ColumnFill, cellFill: CellFill): CellFill {
  const fieldsLeft = { ...cellFill };
  if (fill.value !== undefined || fill.formula !== undefined) {
    delete fieldsLeft.value;
    delete fieldsLeft.formula;
  }
  if (fill.backgroundColor !== undefined) delete fieldsLeft.backgroundColor;
  return fieldsLeft;
}

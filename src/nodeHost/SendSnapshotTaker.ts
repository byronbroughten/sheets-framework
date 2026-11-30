import { Val } from "@byronbroughten/utils/val";

import type { GoogleRequest } from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import {
  HttpSpreadsheet,
  type HttpSpreadsheetProps,
  type SheetValue,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type {
  NumberFormatsByRowId,
  PlannedFormulaTrait,
  PlannedTrait,
  SnapshotColumnPlace,
  SnapshotColumnTypeTrait,
  SnapshotFormulaTrait,
  SnapshotTrait,
} from "../01_SpreadsheetSchema/snapshotTraits.ts";
import { tableLayout } from "../01_SpreadsheetSchema/tableLayout.ts";
import {
  columnFormatRows,
  numberFormatsByRowId,
  tabFormatReads,
} from "./columnFormatRows.ts";
import type { HeldItem } from "./FlushClassifier/flushClassifierTypes.ts";
import type { SendCellWrites } from "./FlushClassifier/SendCellWrites.ts";
import {
  columnKey,
  type FlushSnapshotPlan,
  type KeyableColumn,
  type PlannedColumn,
} from "./flushSnapshotPlan.ts";
import type { ReadsBeforeFlush } from "./ReadsBeforeFlush.ts";
import { ColumnBeforeFlush } from "./SendSnapshotTaker/ColumnBeforeFlush.ts";
import { rowIdsAfterFill } from "./SendSnapshotTaker/rowIdsAfterFill.ts";
import { topDataRowIndexOf } from "./topDataRowIndexOf.ts";

// A body cell whose row's ID cell was blank before the flush that changed the column, which gave it no ID `rowIdsAfterFill` could key it by; named by its sheet row, base 1.
export interface UnkeyedSnapshotCell {
  sheetRow: number;
  value: SheetValue;
}

// A held column as it stood before the send, head rows included, so a deleted column can be recreated where it was.
export interface SnapshotColumn extends SnapshotColumnPlace {
  colIndex: number;
  // The column ID its Table's ID column held before the send, which finds that column after a header rename; undefined where it was blank.
  idColumnId?: string | undefined;
  // From the column ID row to the header row, by position: head rows have no row ID.
  headValues: SheetValue[];
  // Each body cell by the ID its row held before the send, or had filled by the flush that changed the column; a blank included, so restore clears a cell the send filled.
  cellsByRowId: Record<string, SheetValue>;
  // The last value the send wrote to each of those cells, taken from the plan; a cell it wrote none to, or one the plan can't tell, is left out.
  writtenByRowId: Record<string, SheetValue>;
  // Only the non-blank ones, which restore names as homeless.
  cellsWithoutRowId: UnkeyedSnapshotCell[];
}

// What a send changes, as it stood just before the send, and the held items only version history undoes.
export interface SendSnapshot {
  columns: SnapshotColumn[];
  // Planned by sync before the first flush, whose read adds each formula column's body rows.
  traits: SnapshotTrait[];
  versionHistoryItems: HeldItem[];
}

// A planned column and its Table's ID column as they stood before the flush, from the tab's first row; Google trims trailing blanks.
interface ColumnAtFlush extends PlannedColumn {
  values: SheetValue[];
  idsBefore: SheetValue[];
  flushRequests: GoogleRequest[];
  landedEventCount: number;
}

// A saved column's identity across flushes, which may move it.
interface CapturedColumnId {
  tableId: string;
  columnId: string;
}

type RowIdsForProps = Pick<
  ColumnAtFlush,
  "column" | "idsBefore" | "flushRequests"
>;

// A saved column before the send ends, so before its written values are known.
type KeyedSnapshotColumn = Omit<SnapshotColumn, "writtenByRowId">;

// A saved column and where its cells stood when saved, for the send's writes to be joined to it.
interface CapturedSnapshotColumn {
  column: KeyedSnapshotColumn;
  rowIds: SheetValue[];
  landedEventCount: number;
}

interface KeyedColumnProps {
  column: KeyableColumn;
  columnId: string;
  values: SheetValue[];
  rowIds: SheetValue[];
}

type CellsByRowIdProps = Pick<KeyedColumnProps, "values" | "rowIds"> & {
  columnIdRowIndex: number;
};

type FormulaRows = Pick<SnapshotFormulaTrait, "idColumnId" | "formulasByRowId">;

type FormatsByTrait = Map<SnapshotColumnTypeTrait, NumberFormatsByRowId>;

type FormulaRowsProps = Pick<
  ColumnAtFlush,
  "column" | "values" | "idsBefore" | "flushRequests"
>;

export type SendSnapshotTakerProps = HttpSpreadsheetProps;

// One snapshot per send: each column is saved, with its Table's ID column, as it stood before the first flush that changes it, from the gate's reads where they cover it.
export class SendSnapshotTaker {
  private spreadsheet: HttpSpreadsheet;
  private captured: CapturedSnapshotColumn[];
  private capturedColumnKeys: Set<string>;
  private versionHistoryItems: HeldItem[];
  private hasStarted: boolean;
  private plannedTraits: PlannedTrait[];
  // Undefined until the first flush after the traits are planned reads their rows.
  private formulaRowsByTrait: Map<PlannedFormulaTrait, FormulaRows> | undefined;
  // Undefined until that same flush, so a dry run, which captures none, makes no format read.
  private formatsBefore: FormatsByTrait | undefined;
  // Undefined until the send has ended.
  private formatsAfter: FormatsByTrait | undefined;
  constructor(props: SendSnapshotTakerProps) {
    this.spreadsheet = HttpSpreadsheet.init(props);
    this.captured = [];
    this.capturedColumnKeys = new Set();
    this.versionHistoryItems = [];
    this.hasStarted = false;
    this.plannedTraits = [];
    this.formulaRowsByTrait = undefined;
    this.formatsBefore = undefined;
    this.formatsAfter = undefined;
  }
  static init(props: SendSnapshotTakerProps): SendSnapshotTaker {
    return new SendSnapshotTaker(props);
  }
  // Called before the first flush, so every snapshot the send saves holds them; that flush carries each formula fill.
  planTraits(traits: PlannedTrait[]): this {
    this.plannedTraits = traits;
    this.formulaRowsByTrait = undefined;
    this.formatsBefore = undefined;
    this.formatsAfter = undefined;
    return this;
  }
  // Called just before a covered flush goes out, so any flush starts the snapshot; a plan holding nothing takes no read, and one its reads cover takes none, but for the first flush's read of a planned column type's number formats.
  capture(
    {
      columns,
      reads,
      versionHistoryItems,
      landedEventCount,
    }: FlushSnapshotPlan,
    flushRequests: GoogleRequest[],
  ): this {
    this.hasStarted = true;
    this.versionHistoryItems.push(...versionHistoryItems);
    if (this.formulaRowsByTrait === undefined) {
      this.formulaRowsByTrait = this._formulaRowsByTrait(reads, flushRequests);
    }
    if (this.formatsBefore === undefined) {
      this.formatsBefore = this._readFormats(
        this.plannedTraits.filter(isColumnTypeTrait),
        flushRequests,
      );
    }
    const freshColumns = columns.filter(
      ({ column }) => !this._isCaptured(column, reads.columnIdAt(column)),
    );
    const valuesByColumn = this._valuesWithIdColumns(
      freshColumns.map(({ column }) => column),
      reads,
    );
    for (const planned of freshColumns) {
      const { column } = planned;
      this._keepColumn({
        ...planned,
        values: Val.assert(valuesByColumn.get(columnKey(column)), "values"),
        idsBefore: Val.assert(
          valuesByColumn.get(idColumnKey(column)),
          "idsBefore",
        ),
        flushRequests,
        landedEventCount,
      });
    }
    return this;
  }
  // Called once the send has ended, since without it restore can't tell a later format edit from the send's own change.
  readFormatsAfter(): this {
    if (this.formatsBefore === undefined) return this;
    this.formatsAfter = this._readFormats([...this.formatsBefore.keys()], []);
    return this;
  }
  // Undefined when no flush went out and no trait was planned; a send that changed only the generated configs, such as an emptyValueAllowed, flushed nothing yet still has a trait to undo.
  finished(cellWrites: SendCellWrites): SendSnapshot | undefined {
    if (!this.hasStarted && this.plannedTraits.length === 0) return undefined;
    return {
      columns: this.captured.map((captured) => ({
        ...captured.column,
        writtenByRowId: writtenByRowId(captured, cellWrites),
      })),
      traits: this.plannedTraits.map((trait) => {
        if (trait.trait === "columnType") return this._withFormats(trait);
        if (trait.trait !== "formula") return trait;
        const rows = this.formulaRowsByTrait?.get(trait);
        return { ...trait, ...(rows ?? { formulasByRowId: {} }) };
      }),
      versionHistoryItems: this.versionHistoryItems,
    };
  }
  private _withFormats(
    trait: SnapshotColumnTypeTrait,
  ): SnapshotColumnTypeTrait {
    const before = this.formatsBefore?.get(trait);
    if (before === undefined) return trait;
    const after = this.formatsAfter?.get(trait);
    return {
      ...trait,
      numberFormats: { before, ...(after !== undefined ? { after } : {}) },
    };
  }
  // One read, and none for no trait; a trait whose Table, column or ID column is missing is left out.
  private _readFormats(
    traits: SnapshotColumnTypeTrait[],
    flushRequests: GoogleRequest[],
  ): FormatsByTrait {
    if (traits.length === 0) return new Map();
    const tabs = this.spreadsheet.tabFormatCells(tabFormatReads(traits));
    const tabsByGid = new Map(tabs.map((tab) => [tab.sheetGid, tab]));
    return new Map(
      traits.flatMap((trait) => {
        const tab = Val.assert(tabsByGid.get(trait.sheetGid), "the tab read");
        const rows = columnFormatRows({ tab, place: trait, flushRequests });
        return rows === undefined ? [] : [[trait, numberFormatsByRowId(rows)]];
      }),
    );
  }
  // A column with no ID column, or one the reads can't place, keeps no rows, so restore treats each as added since.
  private _formulaRowsByTrait(
    reads: ReadsBeforeFlush,
    flushRequests: GoogleRequest[],
  ): Map<PlannedFormulaTrait, FormulaRows> {
    const placed = this.plannedTraits.flatMap((trait) => {
      if (trait.trait !== "formula") return [];
      const { sheetGid, table, header } = trait;
      const column = reads.keyableColumnAtFlush({
        sheetGid,
        table,
        column: header,
      });
      return column === undefined ? [] : [{ trait, column }];
    });
    const valuesByColumn = this._valuesWithIdColumns(
      placed.map(({ column }) => column),
      reads,
    );
    return new Map(
      placed.map(({ trait, column }) => [
        trait,
        formulaRows({
          column,
          values: Val.assert(valuesByColumn.get(columnKey(column)), "values"),
          idsBefore: Val.assert(
            valuesByColumn.get(idColumnKey(column)),
            "idsBefore",
          ),
          flushRequests,
        }),
      ]),
    );
  }
  // A column is known by its Table and column ID, since an earlier flush may have moved it.
  private _isCaptured(
    { tableId }: KeyableColumn,
    columnId: string | undefined,
  ): boolean {
    return (
      columnId !== undefined &&
      this.capturedColumnKeys.has(capturedKey({ tableId, columnId }))
    );
  }
  // The columns and their Tables' ID columns, each column once, by column key: from the reads, with one read of the cells they don't cover.
  private _valuesWithIdColumns(
    columns: KeyableColumn[],
    reads: ReadsBeforeFlush,
  ): Map<string, SheetValue[]> {
    const propsByKey = new Map(
      columns.flatMap((column) => [
        [columnKey(column), { column, colIndex: column.colIndex, reads }],
        [idColumnKey(column), { column, colIndex: column.idColIndex, reads }],
      ]),
    );
    const columnsByKey = new Map(
      [...propsByKey].map(([key, props]) => [
        key,
        ColumnBeforeFlush.init(props),
      ]),
    );
    const gaps = [...columnsByKey.values()].flatMap((column) =>
      column.gaps.map((gap) => ({ column, gap })),
    );
    const freshValues =
      gaps.length === 0
        ? []
        : this.spreadsheet.columnValues(gaps.map(({ gap }) => gap.a1Range));
    for (const [index, { column, gap }] of gaps.entries()) {
      column.fill(gap, freshValues[index] ?? []);
    }
    return new Map(
      [...columnsByKey].map(([key, column]) => [key, column.values]),
    );
  }
  private _keepColumn({
    column,
    items,
    values,
    idsBefore,
    flushRequests,
    landedEventCount,
  }: ColumnAtFlush): void {
    const columnId = columnIdOf(values[column.columnIdRowIndex]);
    // RunReads.heldColumn drops a column whose ID read blank, so this guards an ID cleared after the dry run, or one the run never read.
    if (columnId === undefined) {
      this.versionHistoryItems.push(...items);
      return;
    }
    if (this._isCaptured(column, columnId)) return;
    this.capturedColumnKeys.add(
      capturedKey({ tableId: column.tableId, columnId }),
    );
    const rowIds = rowIdsFor({ column, idsBefore, flushRequests });
    this.captured.push({
      column: keyedColumn({ column, columnId, values, rowIds }),
      rowIds,
      landedEventCount,
    });
  }
}

function isColumnTypeTrait(
  trait: PlannedTrait,
): trait is SnapshotColumnTypeTrait {
  return trait.trait === "columnType";
}

function idColumnKey({ sheetGid, idColIndex }: KeyableColumn): string {
  return columnKey({ sheetGid, colIndex: idColIndex });
}

function capturedKey({ tableId, columnId }: CapturedColumnId): string {
  return `${tableId}:${columnId}`;
}

function columnIdOf(value: SheetValue | undefined): string | undefined {
  return typeof value === "string" && value !== "" ? value : undefined;
}

// The ID column itself takes no filled ID, so restore never blanks one the send minted.
function rowIdsFor({
  column,
  idsBefore,
  flushRequests,
}: RowIdsForProps): SheetValue[] {
  const { sheetGid, colIndex, idColIndex, columnIdRowIndex } = column;
  if (colIndex === idColIndex) return idsBefore;
  return rowIdsAfterFill({
    idsBefore,
    sheetGid,
    idColIndex,
    topDataRowIndex: topDataRowIndexOf(columnIdRowIndex),
    requests: flushRequests,
  });
}

// Each body row's cell before the fill by its row ID, the ID column keyed as a saved column's is.
function formulaRows({
  column,
  values,
  idsBefore,
  flushRequests,
}: FormulaRowsProps): FormulaRows {
  const rowIds = rowIdsFor({ column, idsBefore, flushRequests });
  return {
    idColumnId: columnIdOf(rowIds[column.columnIdRowIndex]),
    formulasByRowId: cellsByRowIdOf({
      values,
      rowIds,
      columnIdRowIndex: column.columnIdRowIndex,
    }),
  };
}

function cellsByRowIdOf({
  values,
  rowIds,
  columnIdRowIndex,
}: CellsByRowIdProps): Record<string, SheetValue> {
  return Object.fromEntries(
    [...rowIndexById(rowIds, columnIdRowIndex)].map(([rowId, rowIndex]) => [
      rowId,
      values[rowIndex] ?? "",
    ]),
  );
}

// The column's head rows by position and each body row's cell by its row ID.
function keyedColumn({
  column,
  columnId,
  values,
  rowIds,
}: KeyedColumnProps): KeyedSnapshotColumn {
  const { sheetGid, tabTitle, table, tableId, header, colIndex } = column;
  const { columnIdRowIndex } = column;
  const topDataRowIndex = topDataRowIndexOf(columnIdRowIndex);
  const cellsByRowId = cellsByRowIdOf({ values, rowIds, columnIdRowIndex });
  const cellsWithoutRowId: UnkeyedSnapshotCell[] = [];
  for (const [rowIndex, value] of values.entries()) {
    if (rowIndex < topDataRowIndex || value === "") continue;
    if ((rowIds[rowIndex] ?? "") === "") {
      cellsWithoutRowId.push({ sheetRow: rowIndex + 1, value });
    }
  }
  return {
    sheetGid,
    tabTitle,
    table,
    tableId,
    header,
    colIndex,
    columnIdRowIndex,
    columnId,
    idColumnId: columnIdOf(rowIds[columnIdRowIndex]),
    headValues: Array.from(
      { length: tableLayout.headerZoneDepth },
      (_, index) => values[columnIdRowIndex + index] ?? "",
    ),
    cellsByRowId,
    cellsWithoutRowId,
  };
}

function writtenByRowId(
  { column, rowIds, landedEventCount }: CapturedSnapshotColumn,
  cellWrites: SendCellWrites,
): Record<string, SheetValue> {
  const { sheetGid, colIndex, columnIdRowIndex } = column;
  const writtenByRow = cellWrites.writtenIn({
    sheetGid,
    colIndex,
    columnIdRowIndex,
    landedEventCount,
  });
  return Object.fromEntries(
    [...rowIndexById(rowIds, columnIdRowIndex)].flatMap(([rowId, rowIndex]) => {
      const value = writtenByRow.get(rowIndex);
      return value === undefined ? [] : [[rowId, value]];
    }),
  );
}

// A row ID two rows shared is its last row's.
function rowIndexById(
  rowIds: SheetValue[],
  columnIdRowIndex: number,
): Map<string, number> {
  const topDataRowIndex = topDataRowIndexOf(columnIdRowIndex);
  return new Map(
    rowIds.flatMap((rowId, rowIndex) =>
      rowIndex >= topDataRowIndex && rowId !== ""
        ? [[String(rowId), rowIndex]]
        : [],
    ),
  );
}

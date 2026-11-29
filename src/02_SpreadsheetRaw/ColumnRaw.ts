import { Arr, type IndexRange } from "@byronbroughten/utils/arr";

import type {
  CellValue,
  CellValueName,
} from "../00_Source/CellValues/cellValues.ts";
import type {
  ConditionalFormatDeclaration,
  ConditionalFormatRule,
} from "../00_Source/RawSource/ConditionalFormat.ts";
import type {
  EditLockDeclaration,
  EditProtection,
  EditWarningDeclaration,
} from "../00_Source/RawSource/EditProtection.ts";
import type {
  FindReplaceTerms,
  GridRangeProps,
  TableColumnType,
} from "../00_Source/RawSource/RawSource.ts";
import type { ColumnTypeBaseline } from "../01_SpreadsheetSchema/columnBaseline.ts";
import {
  type DuplicateRowId,
  duplicateRowIds,
} from "../01_SpreadsheetSchema/duplicateRowIds.ts";
import {
  type HeadRole,
  headRows,
  type HeadRowValueName,
} from "../01_SpreadsheetSchema/headRows.ts";
import { CellRaw, validateFormulaString } from "./CellRaw.ts";
import { ColumnBaseRaw } from "./ClassBases/ColumnBaseRaw.ts";
import { queuedColumnType } from "./ClassTypes/queuedColumnType.ts";
import type {
  CellFill,
  NewColumnCells,
  NewColumnHeadCells,
  QueuedColumnType,
  TableGridRange,
} from "./ClassTypes/StateRaw.ts";
import { ColumnProfileRaw } from "./ColumnProfileRaw.ts";
import { SpreadsheetRaw } from "./SpreadsheetRaw.ts";
import { TableRaw } from "./TableRaw.ts";

export class ColumnRaw<
  VN extends CellValueName = CellValueName,
> extends ColumnBaseRaw {
  get ss(): SpreadsheetRaw {
    return new SpreadsheetRaw(this.spreadsheetRawProps);
  }
  get table(): TableRaw {
    return new TableRaw(this.tableRawProps);
  }
  get profile(): ColumnProfileRaw {
    return new ColumnProfileRaw(this.columnRawProps);
  }
  // The live names, so formula text stays right after a rename without regenerating.
  get reference(): string {
    const { header } = this.profile;
    if (header === "") {
      throw new Error(
        `Column ${this.colIndex} of ${this.table.tableLabel} has a blank header, so it has no Table reference.`,
      );
    }
    return `${this.table.name}[${header}]`;
  }
  get single(): string {
    return `SINGLE(${this.reference})`;
  }
  get valueArrOrEmpty(): (CellValue<VN> | "")[] {
    return this.table.workingRowIndexes.map((rowIndex) =>
      this.valueOrEmpty(rowIndex),
    );
  }
  get valueArrFilterEmpty(): CellValue<VN>[] {
    return this.valueArrOrEmpty.filter(
      (value): value is CellValue<VN> => value !== "",
    );
  }
  get topCell(): CellRaw<VN> {
    return this.cell(0);
  }
  get dataTableGridRange(): TableGridRange {
    return {
      startRowIndex: 0,
      endRowIndex: this.table.dataRowCount,
      ...this._wholeColumnTableGridRange,
    };
  }
  gridRangeFromRow(startRowIndex: number): GridRangeProps {
    const origin = this.tableOrigin();
    return {
      sheetId: this.sheetGid,
      startRowIndex: origin.sheetRowIndex(startRowIndex),
      startColumnIndex: origin.sheetColIndex(this.colIndex),
      endColumnIndex: origin.sheetColIndex(this.colIndex + 1),
    };
  }
  get workingCellIndexes(): number[] {
    return this.table.workingRowIndexes;
  }
  get cellIndexesFull(): number[] {
    return this.table.rowIndexesFull;
  }
  cell(rowIndex: number): CellRaw<VN> {
    return new CellRaw<VN>({
      ...this.columnRawProps,
      rowIndex,
    });
  }
  headCell<HR extends HeadRole>(headRole: HR): CellRaw<HeadRowValueName<HR>> {
    return new CellRaw<HeadRowValueName<HR>>({
      ...this.columnRawProps,
      rowIndex: headRows.index(headRole),
    });
  }
  valueOrEmpty(rowIndex: number): CellValue<VN> | "" {
    return this.cell(rowIndex).valueOrEmpty();
  }
  // Each value two or more fetched rows hold, by sheet row number: on an ID column, its duplicate row IDs.
  duplicateRowIds(): DuplicateRowId[] {
    const origin = this.tableOrigin();
    return duplicateRowIds.of(
      this.cellIndexesFull.map((rowIndex) => ({
        rowId: String(this.valueOrEmpty(rowIndex)),
        rowNumber: origin.sheetRowIndex(rowIndex) + 1,
      })),
    );
  }
  updateValue(rowIndex: number, newValue: CellValue<VN>): this {
    this.cell(rowIndex).updateValue(newValue);
    return this;
  }
  // State is still mirrored row by row; only the queued request collapses.
  updateAllCells(change: Omit<CellFill<VN>, "formula">): this {
    this.table.assertRowIndexesNotStale();
    this.table.validateNotPrunedToSelection();
    const { dataRowCount } = this.table;
    const { value } = change;
    this.table.rowIndexesFull.forEach((rowIndex) => {
      const row = this.table.row(rowIndex);
      row.validateIsWritable();
      if (value !== undefined && row.rowInWorking()) {
        this.cell(rowIndex).setValueState(value);
      }
    });
    return this._queueFillColumn(
      { startIndex: 0, endIndex: dataRowCount },
      change,
    );
  }
  updateAllFormulas(formula: string): this {
    this.table.assertRowIndexesNotStale();
    validateFormulaString(formula);
    this.table.validateNotPrunedToSelection();
    const { dataRowCount } = this.table;
    this.table.rowIndexesFull.forEach((rowIndex) => {
      this.table.row(rowIndex).validateIsWritable();
    });
    return this._queueFillColumn(
      { startIndex: 0, endIndex: dataRowCount },
      { formula },
    );
  }
  updateWorkingCells(change: Omit<CellFill<VN>, "formula">): this {
    this.table.assertRowIndexesNotStale();
    const rowIndexes = this.workingCellIndexes;
    const { value } = change;
    if (value !== undefined) {
      rowIndexes.forEach((rowIndex) => {
        this.cell(rowIndex).setValueState(value);
      });
    }
    Arr.contiguousRanges(rowIndexes).forEach((rows) => {
      this._queueFillColumn(rows, change);
    });
    return this;
  }
  updateWorkingFormulas(formula: string): this {
    this.table.assertRowIndexesNotStale();
    validateFormulaString(formula);
    Arr.contiguousRanges(this.workingCellIndexes).forEach((rows) => {
      this._queueFillColumn(rows, { formula });
    });
    return this;
  }
  // Reaches every data row like a whole-column fill, so it takes the same guards.
  findReplace(terms: FindReplaceTerms): this {
    this.table.assertRowIndexesNotStale();
    this.table.validateNotPrunedToSelection();
    this.table.queueTableWrite({
      action: "findReplace",
      terms,
      startColIndex: this.colIndex,
      endColIndex: this.colIndex + 1,
    });
    return this;
  }
  // Called only by the Table's column inserts, on the column each just made.
  _initCells({
    hasActionCheckbox,
    isHidden,
    bodyValues = [],
    ...headCells
  }: NewColumnCells): this {
    this._initHeadCells(headCells);
    if (hasActionCheckbox === true) {
      this.headCell("action").updateValue(false).addCheckboxValidation();
    }
    if (isHidden === true) this.table.hideColumnAt(this.colIndex);
    for (const [rowIndex, value] of bodyValues.entries()) {
      this.table.row(rowIndex).updateValue(this.colIndex, value);
    }
    return this;
  }
  private _initHeadCells({
    columnId,
    header,
    groupHeading1,
  }: NewColumnHeadCells): this {
    this.headCell("columnId").updateValue(columnId);
    this.headCell("header").updateValue(header);
    if (groupHeading1 !== undefined) {
      this.headCell("groupHeading1").updateValue(groupHeading1);
    }
    return this;
  }
  updateColumnType(columnType: TableColumnType): this {
    return this._queueColumnType(columnType);
  }
  // Replaces the column's rule too, so a dropdown's values change in the same send.
  updateColumnTypeAndRule(columnType: ColumnTypeBaseline): this {
    return this._queueColumnType(columnType);
  }
  private _queueColumnType(columnType: QueuedColumnType): this {
    this.table.assertTableIsKnown();
    this.table.queueTableWrite({
      action: "updateColumnType",
      colIndex: this.colIndex,
      columnType,
    });
    queuedColumnType.applyTo(
      this._ensureColumnState(this.colIndex),
      columnType,
    );
    return this;
  }
  addConditionalFormatRule(declaration: ConditionalFormatDeclaration): this {
    this.table.addConditionalFormatRuleAt(this.dataTableGridRange, declaration);
    return this;
  }
  removeConditionalFormatRules(): this {
    this.table.removeConditionalFormatRulesAt(this.dataTableGridRange);
    return this;
  }
  removeConditionalFormatRule(rule: ConditionalFormatRule): this {
    this.table.sheet.removeConditionalFormatRule(rule);
    return this;
  }
  addEditWarning(declaration: EditWarningDeclaration = {}): this {
    this.table.addEditWarningAt(this.dataTableGridRange, declaration);
    return this;
  }
  addEditWarningFromRow(
    startRowIndex: number,
    declaration: EditWarningDeclaration = {},
  ): this {
    this.table.addEditWarningAt(
      { startRowIndex, ...this._wholeColumnTableGridRange },
      declaration,
    );
    return this;
  }
  addEditWarningWholeColumn(declaration: EditWarningDeclaration = {}): this {
    this.table.addEditWarningAt(this._wholeColumnTableGridRange, declaration);
    return this;
  }
  addEditLock(declaration: EditLockDeclaration = {}): this {
    this.table.addEditLockAt(this.dataTableGridRange, declaration);
    return this;
  }
  addEditLockWholeColumn(declaration: EditLockDeclaration = {}): this {
    this.table.addEditLockAt(this._wholeColumnTableGridRange, declaration);
    return this;
  }
  removeEditProtections(): this {
    this.table.removeEditProtectionsAt(this.dataTableGridRange);
    return this;
  }
  removeEditProtectionsWholeColumn(): this {
    this.table.removeEditProtectionsAt(this._wholeColumnTableGridRange);
    return this;
  }
  removeEditProtection(protection: EditProtection): this {
    this.table.sheet.removeEditProtection(protection);
    return this;
  }
  gatherFetchWorking(): this {
    this.workingCellIndexes.forEach((rowIndex) => {
      this.cell(rowIndex).gatherFetchRange();
    });
    return this;
  }
  gatherFetchFull(): this {
    this.table.gatherFetchRange(this.table.fullColumnFetchRange(this.colIndex));
    this.tableState.fetchQueue.toFinalize.columns.add(this.colIndex);
    return this;
  }
  // A full-column fetch can hit rows that are entirely blank across every
  // column, which Sheets omits from the response — ensureStateExists
  // backfills those before ensureInWorking tries to touch a cell in them.
  ensureFullWorkingDataCells(): void {
    this.table.rowIndexesFull.forEach((rowIndex) => {
      this.table.row(rowIndex).ensureStateExists();
      this.cell(rowIndex).ensureInWorking();
    });
  }
  private _queueFillColumn(
    { startIndex, endIndex }: IndexRange,
    fill: CellFill<VN>,
  ): this {
    this.table.queueTableWrite({
      action: "fillColumn",
      colIndex: this.colIndex,
      startRowIndex: startIndex,
      endRowIndex: endIndex,
      ...fill,
    });
    return this;
  }
  // No start row, so it runs from the sheet's top.
  private get _wholeColumnTableGridRange(): TableGridRange {
    return { startColIndex: this.colIndex, endColIndex: this.colIndex + 1 };
  }
}

import type { NotEmpty } from "../00_Source/CellValues/cellValues.ts";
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
import {
  toWireValue,
  type Value,
  type ValueName,
  type VnToCvn,
} from "../01_SpreadsheetSchema/configReaders/valueSchemas.ts";
import {
  type HeadRole,
  headRows,
  type HeadRowValueName,
} from "../01_SpreadsheetSchema/headRows.ts";
import type { CellFill } from "../02_SpreadsheetRaw/ClassTypes/StateRaw.ts";
import { ColumnRaw } from "../02_SpreadsheetRaw/ColumnRaw.ts";
import { CellIdentified } from "./CellIdentified.ts";
import { ColumnCommonIdentified } from "./ClassBases/ColumnCommonIdentified.ts";
import type { CellChange } from "./ClassTypes/StateIdentified.ts";
import { TableIdentified } from "./TableIdentified.ts";

export class ColumnIdentified<
  VN extends ValueName = ValueName,
> extends ColumnCommonIdentified<VN> {
  get table(): TableIdentified {
    return new TableIdentified(this.tableIdentifiedProps);
  }
  get raw(): ColumnRaw<VnToCvn<VN>> {
    return new ColumnRaw({
      ...this.tableIdentifiedProps,
      colIndex: this.colIndex,
    });
  }
  get reference(): string {
    return this.raw.reference;
  }
  get single(): string {
    return this.raw.single;
  }
  get workingCellIndexes(): number[] {
    return this.raw.workingCellIndexes;
  }
  get cellIndexesFull(): number[] {
    return this.raw.cellIndexesFull;
  }
  get cellsFull(): CellIdentified<VN>[] {
    return this.cellIndexesFull.map((rowIndex) => this.cell(rowIndex));
  }
  // Through the cells, not straight to Raw, so the value name's blank is read here too.
  get valueArrOrEmpty(): Value<VN>[] {
    return this.table.workingRowIndexes.map((rowIndex) =>
      this.valueOrEmpty(rowIndex),
    );
  }
  get valueArrFilterEmpty(): NotEmpty<Value<VN>>[] {
    return this.valueArrOrEmpty.filter(
      (value): value is NotEmpty<Value<VN>> => value !== "",
    );
  }
  get valueArrNotEmpty(): NotEmpty<Value<VN>>[] {
    return this.table.workingRowIndexes.map((rowIndex) =>
      this.cell(rowIndex).valueNotEmpty(),
    );
  }
  get workingCells(): CellIdentified<VN>[] {
    return this.workingCellIndexes.map((rowIndex) => this.cell(rowIndex));
  }

  headCell<HR extends HeadRole>(
    headRole: HR,
  ): CellIdentified<HeadRowValueName<HR>> {
    return new CellIdentified<HeadRowValueName<HR>>({
      ...this.tableIdentifiedProps,
      columnId: this.columnId,
      rowIndex: headRows.index(headRole),
    });
  }
  prepFetchSpecific(rowIndexes: number[]): this {
    for (const rowIndex of rowIndexes) {
      this.cell(rowIndex).prepFetch();
    }
    return this;
  }
  prepFetchWorking(): this {
    return this.prepFetchSpecific(this.workingCellIndexes);
  }
  prepFetchFull(): this {
    this.fetchTargets.push({
      kind: "fullDataColumn",
      column: this.columnId,
    });
    return this;
  }
  hasValue(value: Value<VN>): boolean {
    return this.valueArrOrEmpty.includes(value);
  }
  valueOrEmpty(rowIndex: number): Value<VN> {
    return this.cell(rowIndex).valueOrEmpty();
  }
  valueNotEmpty(rowIndex: number): NotEmpty<Value<VN>> {
    return this.cell(rowIndex).valueNotEmpty();
  }
  cell(rowIndex: number): CellIdentified<VN> {
    return new CellIdentified({
      ...this.columnIdentifiedProps,
      rowIndex,
    });
  }
  workingCellsToDefault(): void {
    for (const cell of this.workingCells) {
      cell.updateToDefault();
    }
  }
  allCellsToDefault(): void {
    for (const cell of this.cellsFull) {
      cell.updateToDefault();
    }
  }
  updateAllCells(change: CellChange<VN>): this {
    this.raw.updateAllCells(this._rawChange(change));
    return this;
  }
  updateWorkingCells(change: CellChange<VN>): this {
    this.raw.updateWorkingCells(this._rawChange(change));
    return this;
  }
  updateAllFormulas(formula: string): this {
    this.schema.validateIsFormula();
    this.raw.updateAllFormulas(formula);
    return this;
  }
  updateWorkingFormulas(formula: string): this {
    this.schema.validateIsFormula();
    this.raw.updateWorkingFormulas(formula);
    return this;
  }
  updateColumnType(columnType: TableColumnType): this {
    this.raw.updateColumnType(columnType);
    return this;
  }
  // Google matches the text, so neither string is checked against the value config.
  findReplace(terms: FindReplaceTerms): this {
    this.raw.findReplace(terms);
    return this;
  }
  addConditionalFormatRule(declaration: ConditionalFormatDeclaration): this {
    this.raw.addConditionalFormatRule(declaration);
    return this;
  }
  removeConditionalFormatRules(): this {
    this.raw.removeConditionalFormatRules();
    return this;
  }
  removeConditionalFormatRule(rule: ConditionalFormatRule): this {
    this.raw.removeConditionalFormatRule(rule);
    return this;
  }
  gridRangeFromRow(startRowIndex: number): GridRangeProps {
    return this.raw.gridRangeFromRow(startRowIndex);
  }
  addEditWarning(declaration: EditWarningDeclaration = {}): this {
    this.raw.addEditWarning(declaration);
    return this;
  }
  addEditWarningFromRow(
    startRowIndex: number,
    declaration: EditWarningDeclaration = {},
  ): this {
    this.raw.addEditWarningFromRow(startRowIndex, declaration);
    return this;
  }
  addEditWarningWholeColumn(declaration: EditWarningDeclaration = {}): this {
    this.raw.addEditWarningWholeColumn(declaration);
    return this;
  }
  addEditLock(declaration: EditLockDeclaration = {}): this {
    this.raw.addEditLock(declaration);
    return this;
  }
  addEditLockWholeColumn(declaration: EditLockDeclaration = {}): this {
    this.raw.addEditLockWholeColumn(declaration);
    return this;
  }
  removeEditProtections(): this {
    this.raw.removeEditProtections();
    return this;
  }
  removeEditProtectionsWholeColumn(): this {
    this.raw.removeEditProtectionsWholeColumn();
    return this;
  }
  removeEditProtection(protection: EditProtection): this {
    this.raw.removeEditProtection(protection);
    return this;
  }
  anchoredA1(colIndex = this.colIndex): string {
    return this.table.anchoredA1({ colIndex });
  }
  emptyWorkingCellsToDefault(): this {
    for (const cell of this.workingCells) {
      if (cell.raw.isEmpty) {
        cell.updateToDefault();
      }
    }
    return this;
  }

  // A colour-only write is legitimate on a formula column; a value is not.
  private _rawChange({
    value,
    ...rest
  }: CellChange<VN>): CellFill<VnToCvn<VN>> {
    if (value === undefined) return rest;
    this.schema.validateDataNotFormula();
    return { ...rest, value: toWireValue(value) };
  }
}

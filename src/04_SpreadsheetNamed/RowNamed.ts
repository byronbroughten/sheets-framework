import { Obj } from "@byronbroughten/utils/obj";

import type { NotEmpty } from "../00_Source/CellValues/cellValues.ts";
import type {
  ColumnName,
  ColumnValue,
  ColumnValueDeclared,
  SheetDataValues,
  SheetDataValuesDeclared,
  SheetDataValuesNotEmpty,
} from "../01_SpreadsheetSchema/configReaders/columnConfigsTypes.ts";
import type { TableName } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import type { RowRaw } from "../02_SpreadsheetRaw/RowRaw.ts";
import { RowIdentified } from "../03_SpreadsheetIdentified/RowIdentified.ts";
import { blankColumnsMessage, type CellNamed } from "./CellNamed.ts";
import { RowBaseNamed } from "./ClassBases/RowBaseNamed.ts";
import { TableNamed } from "./TableNamed.ts";

export class RowNamed<TN extends TableName> extends RowBaseNamed<TN> {
  get table(): TableNamed<TN> {
    return new TableNamed(this.sheetNamedProps);
  }
  get identified(): RowIdentified {
    return new RowIdentified({
      ...this.rowNamedProps,
      ...this.table.tableAddress,
    });
  }
  get raw(): RowRaw {
    return this.identified.raw;
  }
  get workingCellNames(): ColumnName<TN>[] {
    return this.identified.workingColumnIds.map((columnId) =>
      this.schema.colNameByColumnId(columnId),
    );
  }
  get isBlank(): boolean {
    return this.identified.isBlank;
  }

  cell<CN extends ColumnName<TN>>(columnName: CN): CellNamed<TN, CN> {
    return this.table.column(columnName).cell(this.rowIndex);
  }
  /** Throws on a row never fetched, so a decision branching on this cell queues its fetch in the same cycle, or says at the call site what an unfetched row means. */
  valueOrEmpty<CN extends ColumnName<TN>>(columnName: CN): ColumnValue<TN, CN> {
    return this.cell(columnName).valueOrEmpty();
  }
  valueNotEmpty<CN extends ColumnName<TN>>(
    columnName: CN,
  ): NotEmpty<ColumnValue<TN, CN>> {
    return this.cell(columnName).valueNotEmpty();
  }
  /** Throws on a row never fetched, so a decision branching on this cell queues its fetch in the same cycle, or says at the call site what an unfetched row means. */
  value<CN extends ColumnName<TN>>(
    columnName: CN,
  ): ColumnValueDeclared<TN, CN> {
    return this.cell(columnName).value();
  }
  valuesOrEmpty<CN extends ColumnName<TN>>(
    columnName: CN,
    ...columnNames: CN[]
  ): SheetDataValues<TN, CN> {
    return this._valuesRefusingBlanks(
      [columnName, ...columnNames],
      () => false,
    );
  }
  valuesNotEmpty<CN extends ColumnName<TN>>(
    columnName: CN,
    ...columnNames: CN[]
  ): SheetDataValuesNotEmpty<TN, CN> {
    return this._valuesRefusingBlanks(
      [columnName, ...columnNames],
      () => true,
    ) as SheetDataValuesNotEmpty<TN, CN>;
  }
  values<CN extends ColumnName<TN>>(
    columnName: CN,
    ...columnNames: CN[]
  ): SheetDataValuesDeclared<TN, CN> {
    return this._valuesRefusingBlanks(
      [columnName, ...columnNames],
      (name) => !this.cell(name).schema.emptyValueAllowed,
    ) as SheetDataValuesDeclared<TN, CN>;
  }
  // The column's own Empty value allowed tick is the only record of mandatoriness.
  blankRequiredColumnNames(): ColumnName<TN>[] {
    return this.workingCellNames.filter((columnName) => {
      const cell = this.cell(columnName);
      return !cell.schema.emptyValueAllowed && cell.valueOrEmpty() === "";
    });
  }
  updateCellsToDefault(...columnNames: ColumnName<TN>[]): RowNamed<TN> {
    for (const columnName of columnNames) {
      this.cell(columnName).updateToDefault();
    }
    return this;
  }
  updateValue<CN extends ColumnName<TN>>(
    columnName: CN,
    value: ColumnValue<TN, CN>,
  ): RowNamed<TN> {
    this.cell(columnName).updateValue(value);
    return this;
  }
  clearValues(): RowNamed<TN> {
    this.identified.clearValues();
    return this;
  }
  delete(): void {
    this.identified.delete();
  }
  updateValues(values: Partial<SheetDataValues<TN>>): RowNamed<TN> {
    for (const [columnName, value] of Obj.entries(values)) {
      this.updateValue(columnName, value as ColumnValue<TN, typeof columnName>);
    }
    return this;
  }
  prepFetchFull(): this {
    this.identified.prepFetchFull();
    return this;
  }

  // One throw naming every refused blank, so the operator fixes the row in one pass.
  private _valuesRefusingBlanks<CN extends ColumnName<TN>>(
    columnNames: CN[],
    refusesBlank: (columnName: CN) => boolean,
  ): SheetDataValues<TN, CN> {
    const values = {} as SheetDataValues<TN, CN>;
    const refused: CN[] = [];
    for (const columnName of columnNames) {
      const value = this.valueOrEmpty(columnName);
      if (value === "" && refusesBlank(columnName)) {
        refused.push(columnName);
      }
      values[columnName] = value as SheetDataValues<TN, CN>[CN];
    }
    if (refused.length > 0) {
      throw new Error(
        blankColumnsMessage({
          columnNames: refused,
          tableName: this.tableName,
          rowLabel: this.raw.rowLabel(this.rowIndex),
        }),
      );
    }
    return values;
  }
}

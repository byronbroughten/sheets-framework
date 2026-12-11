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
import type { RgbColor } from "../00_Source/RawSource/RgbColor.ts";
import type {
  ColumnIsFormula,
  ColumnName,
  ColumnValue,
  ColumnValueDeclared,
  ColumnValueName,
} from "../01_SpreadsheetSchema/configReaders/columnConfigsTypes.ts";
import type { TableName } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import type {
  Value,
  ValueName,
  VnToCvn,
} from "../01_SpreadsheetSchema/configReaders/valueSchemas.ts";
import type { CellRaw } from "../02_SpreadsheetRaw/CellRaw.ts";
import type { CellIdentified } from "../03_SpreadsheetIdentified/CellIdentified.ts";
import { CellBaseNamed } from "./ClassBases/CellBaseNamed.ts";
import { ColumnNamed } from "./ColumnNamed.ts";

export class CellNamed<
  TN extends TableName,
  CN extends ColumnName<TN> = ColumnName<TN>,
> extends CellBaseNamed<TN, CN> {
  get column(): ColumnNamed<TN, CN> {
    return new ColumnNamed(this.columnNamedProps);
  }
  get identified(): CellIdentified<ColumnValueName<TN, CN>> {
    return this.column.identified.cell(this.rowIndex);
  }
  get raw(): CellRaw<VnToCvn<ColumnValueName<TN, CN>>> {
    return this.identified.raw;
  }
  get isInWorking(): boolean {
    return this.identified.isInWorking;
  }

  /** Throws on a row never fetched, so a decision branching on this cell queues its fetch in the same cycle, or says at the call site what an unfetched row means. */
  valueOrEmpty(): ColumnValue<TN, CN> {
    return this.identified.valueOrEmpty();
  }
  // Checked here, not delegated, so the message names the column the caller wrote.
  valueNotEmpty(): NotEmpty<ColumnValue<TN, CN>> {
    const value = this.valueOrEmpty();
    if (value === "") {
      throw new Error(
        blankColumnsMessage({
          columnNames: [this.columnName],
          tableName: this.tableName,
          rowLabel: this.identified.raw.rowLabel(this.rowIndex),
        }),
      );
    } else {
      return value as NotEmpty<ColumnValue<TN, CN>>;
    }
  }
  /** Throws on a row never fetched, so a decision branching on this cell queues its fetch in the same cycle, or says at the call site what an unfetched row means. */
  value(): ColumnValueDeclared<TN, CN> {
    if (this.schema.canBeEmpty) {
      return this.valueOrEmpty() as ColumnValueDeclared<TN, CN>;
    }
    return this.valueNotEmpty() as ColumnValueDeclared<TN, CN>;
  }
  updateValue(value: ColumnValue<TN, CN>): this {
    this.identified.updateValue(value);
    return this;
  }
  updateFormula(
    formula: ColumnIsFormula<TN, CN> extends true ? string : never,
  ): this {
    this.identified.updateFormula(formula);
    return this;
  }
  updateBackgroundColor(backgroundColor: RgbColor): this {
    this.identified.updateBackgroundColor(backgroundColor);
    return this;
  }
  updateToDefault(): this {
    this.identified.updateToDefault();
    return this;
  }

  // eslint-disable-next-line style/parameter-shape -- the pair is assignable one way only, yet `Value` includes string, so a call could pass a value name and a value in the wrong order and compile.
  setValueType({
    valueName,
    value,
  }: {
    valueName: ValueName;
    value: Value;
  }): this {
    if (this.schema.valueName !== valueName) {
      throw new Error(
        `Value name ${valueName} does not match varb value name ${this.schema.valueName}`,
      );
    }
    const validated = this.schema.validate(value);
    this.updateValue(validated as ColumnValue<TN, CN>);
    return this;
  }
  addConditionalFormatRule(declaration: ConditionalFormatDeclaration): this {
    this.identified.addConditionalFormatRule(declaration);
    return this;
  }
  removeConditionalFormatRules(): this {
    this.identified.removeConditionalFormatRules();
    return this;
  }
  removeConditionalFormatRule(rule: ConditionalFormatRule): this {
    this.identified.removeConditionalFormatRule(rule);
    return this;
  }
  addEditWarning(declaration: EditWarningDeclaration = {}): this {
    this.identified.addEditWarning(declaration);
    return this;
  }
  addEditLock(declaration: EditLockDeclaration = {}): this {
    this.identified.addEditLock(declaration);
    return this;
  }
  removeEditProtections(): this {
    this.identified.removeEditProtections();
    return this;
  }
  removeEditProtection(protection: EditProtection): this {
    this.identified.removeEditProtection(protection);
    return this;
  }
  anchoredA1(columnName: ColumnName<TN> = this.columnName): string {
    const { colIndex } = this.column.table.columnIdentified(columnName);
    return this.identified.anchoredA1(colIndex);
  }
}

interface BlankColumns {
  columnNames: readonly string[];
  tableName: string;
  rowLabel: string;
}

export function blankColumnsMessage({
  columnNames,
  tableName,
  rowLabel,
}: BlankColumns): string {
  const quoted = columnNames.map((columnName) => `"${columnName}"`).join(", ");
  if (columnNames.length === 1) {
    return `Column ${quoted} of sheet "${tableName}" is empty in ${rowLabel}.`;
  }
  return `Columns ${quoted} of sheet "${tableName}" are empty in ${rowLabel}.`;
}

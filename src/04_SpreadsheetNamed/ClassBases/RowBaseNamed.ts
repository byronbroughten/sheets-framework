import type { TableName } from "../../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { TableSchema } from "../../01_SpreadsheetSchema/configReaders/TableSchema.ts";
import { TableBaseNamed, type TableNamedProps } from "./TableBaseNamed.ts";

export interface RowNamedProps<
  TN extends TableName,
> extends TableNamedProps<TN> {
  rowIndex: number;
}

export class RowBaseNamed<TN extends TableName> extends TableBaseNamed<TN> {
  declare readonly rowIndex: number;

  constructor({ rowIndex, ...props }: RowNamedProps<TN>) {
    super(props);
    this.rowIndex = rowIndex;
  }

  get schema(): TableSchema<TN> {
    return TableSchema.fromSheetName(this.tableName);
  }
  get rowNamedProps(): RowNamedProps<TN> {
    return {
      ...this.sheetNamedProps,
      rowIndex: this.rowIndex,
    };
  }
}

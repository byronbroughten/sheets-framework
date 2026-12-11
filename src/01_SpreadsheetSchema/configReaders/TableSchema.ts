import { Val } from "@byronbroughten/utils/val";

import { dimensionIds } from "../dimensionIds.ts";
import { SpreadsheetBaseSchema } from "../SpreadsheetBaseSchema.ts";
import {
  type ColumnName,
  getColumnTraitById,
  getColumnTraitByName,
  getSheetColumnNames,
  getTableColumnIds,
} from "./columnConfigsTypes.ts";
import { ColumnSchema } from "./ColumnSchema.ts";
import {
  getTableTraitByName,
  type TableConfig,
  tableConfigsByTableId,
  tableKeysByGid,
  type TableName,
} from "./tableConfigsTypes.ts";

function tableNameFromGid(sheetGid: number): TableName {
  const byGid = tableKeysByGid();
  const [tableKey, ...otherKeys] = byGid.get(sheetGid) ?? [];
  if (tableKey === undefined) {
    throw new Error(
      `Invalid sheetGid: ${sheetGid}. Must be one of: ${[...byGid.keys()].join(", ")}`,
    );
  }
  if (otherKeys.length > 0) {
    throw new Error(
      `Sheet gid ${sheetGid} holds several managed Tables (${[tableKey, ...otherKeys].join(", ")}); reach one by its Table ID.`,
    );
  }
  return tableKey;
}

export interface TableSchemaProps<TN extends TableName> {
  sheetGid: number;
  tableName: TN;
}

export class TableSchema<
  TN extends TableName = TableName,
> extends SpreadsheetBaseSchema {
  declare readonly sheetGid: number;
  declare readonly tableName: TN;

  constructor({ sheetGid, tableName }: TableSchemaProps<TN>) {
    super();
    this.sheetGid = sheetGid;
    this.tableName = tableName;
  }

  // With another Table the configs record on its sheet.
  get isSharingSheet(): boolean {
    return (tableKeysByGid().get(this.sheetGid)?.length ?? 0) > 1;
  }
  get tableId(): string {
    return this.trait("tableId");
  }
  get idPrefix(): string {
    return this.trait("idPrefix");
  }
  get columnIds(): MapIterator<string> {
    return getTableColumnIds(this.tableName);
  }
  get columnNames(): ColumnName<TN>[] {
    return getSheetColumnNames(this.tableName);
  }
  get nonFormulaColumnIds(): string[] {
    return [...this.columnIds].filter(
      (columnId) => !this._isFormulaColumn(columnId),
    );
  }
  get formulaColumnIds(): string[] {
    return [...this.columnIds].filter((columnId) =>
      this._isFormulaColumn(columnId),
    );
  }

  static fromSheetName<TN extends TableName>(tableName: TN): TableSchema<TN> {
    return new TableSchema({
      tableName,
      sheetGid: getTableTraitByName(tableName, "sheetGid"),
    });
  }
  // Only for a sheet the configs record one Table on.
  static fromSheetGid(sheetGid: number): TableSchema {
    return new TableSchema({
      sheetGid,
      tableName: tableNameFromGid(sheetGid),
    });
  }
  static fromTableId(tableId: string): TableSchema {
    const { tableKey } = Val.assert(
      tableConfigsByTableId().get(tableId),
      `Table config for tableId ${tableId}`,
    );
    return TableSchema.fromSheetName(tableKey as TableName);
  }
  trait<TK extends keyof TableConfig>(key: TK): TableConfig[TK] {
    return getTableTraitByName(this.tableName, key);
  }
  makeRowId(): string {
    return dimensionIds.row({ idPrefix: this.idPrefix });
  }
  // Goes by the columnId index, since by name would scan the Table.
  colNameByColumnId(columnId: string): ColumnName<TN> {
    return getColumnTraitById({
      tableName: this.tableName,
      columnId,
      key: "columnName",
    }) as ColumnName<TN>;
  }
  columnByName<CN extends ColumnName<TN>>(
    columnName: CN,
  ): ColumnSchema<TN, CN> {
    return new ColumnSchema({
      ...this.sheetSchemaProps,
      columnName,
      columnId: getColumnTraitByName({
        tableName: this.tableName,
        columnName,
        key: "columnId",
      }),
    });
  }
  columnById(columnId: string): ColumnSchema<TN, ColumnName<TN>> {
    return new ColumnSchema({
      ...this.sheetSchemaProps,
      columnId,
      columnName: this.colNameByColumnId(columnId),
    });
  }
  columnIdByHeader(header: string): string {
    const columnId = [...this.columnIds].find(
      (id) =>
        getColumnTraitById({
          tableName: this.tableName,
          columnId: id,
          key: "header",
        }) === header,
    );
    if (columnId === undefined) {
      throw new Error(`"${this.tableName}" has no column headed "${header}".`);
    }
    return columnId;
  }
  columnSpecifierToStandard(
    columnSpecifier: ColumnName<TN> | ColumnName<TN>[] | "allColumns",
  ): ColumnName<TN>[] {
    if (columnSpecifier === "allColumns") {
      return this.columnNames;
    } else if (Array.isArray(columnSpecifier)) {
      return columnSpecifier;
    }
    return [columnSpecifier];
  }

  private get sheetSchemaProps(): TableSchemaProps<TN> {
    return { sheetGid: this.sheetGid, tableName: this.tableName };
  }
  private _isFormulaColumn(columnId: string): boolean {
    return getColumnTraitById({
      tableName: this.tableName,
      columnId,
      key: "isFormula",
    });
  }
}

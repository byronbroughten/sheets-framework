import { Obj } from "@byronbroughten/utils/obj";
import { SerialDate } from "@byronbroughten/utils/serial-date";
import { SerialDateTime } from "@byronbroughten/utils/serial-date-time";
import { Val } from "@byronbroughten/utils/val";

import type { SheetPropertiesFetchOptions } from "../00_Source/RawSource/RawSource.ts";
import { SpreadsheetSchema } from "../01_SpreadsheetSchema/configReaders/SpreadsheetSchema.ts";
import type { TableName } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import type { TableDuplicateRowIds } from "../01_SpreadsheetSchema/duplicateRowIds.ts";
import type { FindReplaceProps } from "../02_SpreadsheetRaw/ClassTypes/StateRaw.ts";
import { SpreadsheetRaw } from "../02_SpreadsheetRaw/SpreadsheetRaw.ts";
import { SpreadsheetIdentified } from "../03_SpreadsheetIdentified/SpreadsheetIdentified.ts";
import type { TableIdentified } from "../03_SpreadsheetIdentified/TableIdentified.ts";
import type { GatherDataPrerequisitesProps } from "../03_SpreadsheetIdentified/TableIdentified/TableColumnResolverIdentified.ts";
import { SpreadsheetBaseNamed } from "./ClassBases/SpreadsheetBaseNamed.ts";
import { SheetNamed } from "./SheetNamed.ts";
import { TableNamed } from "./TableNamed.ts";
import {
  type SheetNameWithIdColumn,
  tableNamesWithIdColumn,
} from "./TableNameGroups.ts";
import {
  type ColumnSpecifierNamed,
  type FetchColumnSpecifierNamed,
  type FetchPropsNamed,
  type FetchPropsStandardNamed,
  type NamedSheets,
  type RowSpecifierName,
  type SheetColumnNamesStandard,
} from "./Types/NamedState.ts";

export class SpreadsheetNamed extends SpreadsheetBaseNamed {
  static init(): SpreadsheetNamed {
    return new SpreadsheetNamed(SpreadsheetNamed.initSpreadsheetNamedProps());
  }
  get schema(): SpreadsheetSchema {
    return new SpreadsheetSchema();
  }
  get raw(): SpreadsheetRaw {
    return new SpreadsheetRaw(this.spreadsheetRawProps);
  }
  get identified(): SpreadsheetIdentified {
    return new SpreadsheetIdentified(this.spreadsheetIdentifiedProps);
  }
  today(): SerialDate {
    return SerialDate.fromInstant(new Date(), this.raw.timeZone);
  }
  now(): string {
    return SerialDateTime.nowTimestamp(this.raw.timeZone);
  }
  get serialDate(): typeof SerialDate & { today(): SerialDate } {
    return { ...SerialDate, today: () => this.today() };
  }
  table<TN extends TableName>(tableName: TN): TableNamed<TN> {
    return new TableNamed({
      tableName,
      ...this.spreadsheetNamedProps,
    });
  }
  tables<TN extends TableName>(...tableNames: TN[]): NamedSheets<TN> {
    return tableNames.reduce((acc, tableName) => {
      acc[tableName] = this.table(tableName);
      return acc;
    }, {} as NamedSheets<TN>);
  }
  sheet(sheetTitle: string): SheetNamed {
    this.raw.ensureAllSheetPropertiesAreFetched();
    return new SheetNamed({
      ...this.spreadsheetNamedProps,
      sheetGid: Val.assert(
        this._sheetGidByTitle(sheetTitle),
        `A sheet titled "${sheetTitle}"`,
      ),
    });
  }
  private _sheetGidByTitle(sheetTitle: string): number | undefined {
    for (const [sheetGid, sheetState] of this.sheetsStateRaw) {
      if (sheetState.working.title === sheetTitle) return sheetGid;
    }
    return undefined;
  }
  get activeSheetNames(): TableName[] {
    return this.identified.activeSheets.map((sheet) => sheet.tableName);
  }
  get activeSheets(): TableNamed<TableName>[] {
    return this.activeSheetNames.map((tableName) => this.table(tableName));
  }
  fetchAllPrepped(props: GatherDataPrerequisitesProps = {}): SpreadsheetNamed {
    this.identified.fetchAllPrepped(props);
    return this;
  }
  fetch<TN extends TableName>(
    ...props: FetchPropsNamed<TN>[]
  ): NamedSheets<TN> {
    const standardizedProps = this._standardizeProps(props);
    standardizedProps.forEach((props) => this._prepFetchStandardProps(props));
    this.fetchAllPrepped();
    const sheetNames = sheetNamesFromReqProps(standardizedProps);
    return this.tables(...sheetNames);
  }
  private _standardizeProps<TN extends TableName>(
    propsArr: FetchPropsNamed<TN>[],
  ): FetchPropsStandardNamed<TN>[] {
    return propsArr.map((props) => {
      const { rowSpecifier } = props;
      const sheetColumnNames = this._standardizeColumnSpecifiers(props);
      return { rowSpecifier, sheetColumnNames };
    });
  }

  private _standardizeColumnSpecifiers<TN extends TableName>(
    columnSpecifier: FetchColumnSpecifierNamed<TN>,
  ): SheetColumnNamesStandard<TN> {
    if (columnSpecifier.sheetColumnMode === "all") {
      return this._allColumnNamesOf(
        this.schema.sheetNames,
      ) as SheetColumnNamesStandard<TN>;
    } else if (columnSpecifier.sheetColumnMode === "allColumns") {
      const sheetNames = Array.isArray(columnSpecifier.sheetNames)
        ? columnSpecifier.sheetNames
        : [columnSpecifier.sheetNames];
      return this._allColumnNamesOf(sheetNames);
    } else if (columnSpecifier.sheetColumnMode === "specific") {
      const sheetColumnNames = columnSpecifier.sheetColumnNames;
      return Obj.keys(sheetColumnNames).reduce((acc, tableName) => {
        const schema = this.schema.sheetByName(tableName);
        acc[tableName] = schema.columnSpecifierToStandard(
          Val.assert<ColumnSpecifierNamed<TN>>(
            sheetColumnNames[tableName],
            `sheetColumnNames[${tableName}]`,
          ),
        );
        return acc;
      }, {} as SheetColumnNamesStandard<TN>);
    } else {
      throw new Error(
        `Invalid sheetColumnMode: ${
          (columnSpecifier as FetchColumnSpecifierNamed<TN>).sheetColumnMode
        }. Must be a valid ColumnMode.`,
      );
    }
  }

  private _allColumnNamesOf<TN extends TableName>(
    sheetNames: readonly TN[],
  ): SheetColumnNamesStandard<TN> {
    return sheetNames.reduce((acc, tableName) => {
      acc[tableName] = this.schema.sheetByName(tableName).columnNames;
      return acc;
    }, {} as SheetColumnNamesStandard<TN>);
  }
  private _prepFetchStandardProps({
    rowSpecifier,
    sheetColumnNames,
  }: FetchPropsStandardNamed): void {
    const specifiers =
      typeof rowSpecifier === "string" ? [rowSpecifier] : rowSpecifier;
    Obj.keys(sheetColumnNames).forEach((tableName) => {
      const columnNames = Val.assert(
        sheetColumnNames[tableName],
        `sheetColumnNames[${tableName}]`,
      );
      const table = this.table(tableName);
      const identifiedTable = table.identified;
      columnNames.forEach((columnName) => {
        const columnId = table.schema.columnByName(columnName).columnId;
        specifiers.forEach((specifier) => {
          prepFetchRowSpecifier(identifiedTable, specifier, columnId);
        });
      });
    });
  }
  get sheetsOfSchema(): TableNamed<TableName>[] {
    return this.schema.sheetNames.map((tableName) => this.table(tableName));
  }
  batchUpdateGSheets(): void {
    this.identified.batchUpdateGSheets();
  }
  // The scope is explicit here because allSheets has no narrower home.
  findReplace(props: FindReplaceProps): this {
    this.raw.findReplace(props);
    return this;
  }
  discardQueuedChanges(): this {
    this.raw.discardQueuedChanges();
    return this;
  }
  fetchAllSheetProperties(options?: SheetPropertiesFetchOptions): this {
    this.raw.fetchAllSheetProperties(options);
    return this;
  }
  ensureAllSheetPropertiesAreFetched(): this {
    this.raw.ensureAllSheetPropertiesAreFetched();
    return this;
  }
  // Not flushed, so the caller's flush carries the IDs.
  fillMissingRowIds(
    tableNames: SheetNameWithIdColumn[] = tableNamesWithIdColumn(),
  ): void {
    // could potentially be reconfigured to not rely on the schema.
    const idSheets = tableNames.map((tableName) =>
      this._tableWithIdPrefix(tableName),
    );
    for (const sheet of idSheets) {
      sheet.column("id").prepFetchFull();
    }
    this.fetchAllPrepped();
    for (const sheet of idSheets) {
      sheet.column("id").emptyWorkingCellsToDefault();
    }
  }
  // Fetches the head rows: a configured Table, or ID column, a person deleted from the sheet has no IDs to read or fill.
  liveTableNamesWithIdColumn(): SheetNameWithIdColumn[] {
    this.ensureAllSheetPropertiesAreFetched();
    const tables = tableNamesWithIdColumn()
      .map((tableName) => this.table(tableName))
      .filter(({ schema }) => this.raw.tableIdIsActive(schema.tableId));
    for (const { identified } of tables) {
      identified.columnResolver.gatherDataPrerequisites();
    }
    this.identified.fetchAllGathered();
    return tables.flatMap(({ tableName, identified, schema }) => {
      const { columnId } = schema.columnByName("id");
      if (!identified.columnResolver.hasColumnId(columnId)) return [];
      return [tableName];
    });
  }
  // Fetches the ID columns, then each Table holding one row ID in two or more rows.
  duplicateRowIds(tableNames: SheetNameWithIdColumn[]): TableDuplicateRowIds[] {
    const tables = tableNames.map((tableName) => this.table(tableName));
    for (const table of tables) {
      table.column("id").prepFetchFull();
    }
    this.fetchAllPrepped();
    return tables.flatMap((table): TableDuplicateRowIds[] => {
      const rowIds = table.column("id").raw.duplicateRowIds();
      if (rowIds.length === 0) return [];
      return [{ table: table.tableName, rowIds }];
    });
  }
  private _tableWithIdPrefix(
    tableName: SheetNameWithIdColumn,
  ): TableNamed<SheetNameWithIdColumn> {
    const table = this.table(tableName);
    if (!table.schema.trait("idPrefix")) {
      throw new Error(
        `Cannot fill missing row IDs in sheet "${tableName}" because it does not have an "ID prefix" defined in the schema.`,
      );
    }
    return table;
  }
  toast(message: string): void {
    this.raw.toast(message);
  }
}

function sheetNamesFromReqProps<TN extends TableName>(
  propsArr: FetchPropsStandardNamed<TN>[],
): Set<TN> {
  return new Set(propsArr.flatMap((props) => Obj.keys(props.sheetColumnNames)));
}

function prepFetchRowSpecifier(
  table: TableIdentified,
  rowSpecifier: RowSpecifierName,
  columnId: string,
): void {
  const schema = table.schema;
  const column = table.column(columnId);
  switch (rowSpecifier) {
    case "data":
      column.prepFetchFull();
      break;
    case "topDatum":
      column.cell(0).prepFetch();
      break;
    case "actions":
      column.cell(schema.actionRowIndex).prepFetch();
      break;
    case "columnIds":
      column.cell(schema.colIdRowIndex).prepFetch();
      break;
    case "headers":
      column.cell(schema.tableHeaderRowIndex).prepFetch();
      break;
    case "all":
      (["headers", "actions", "columnIds", "data"] as const).forEach(
        (specifier) => prepFetchRowSpecifier(table, specifier, columnId),
      );
      break;
    default:
      throw new Error(
        `Invalid rowSpecifier: ${rowSpecifier as string}. Must be a valid RowSpecifierName.`,
      );
  }
}

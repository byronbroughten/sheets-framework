import type { SheetEdit } from "../00_Source/PlatformEvents/sheetEdit.ts";
import { SpreadsheetSchema } from "../01_SpreadsheetSchema/configReaders/SpreadsheetSchema.ts";
import { TableSchema } from "../01_SpreadsheetSchema/configReaders/TableSchema.ts";
import { SpreadsheetRaw } from "../02_SpreadsheetRaw/SpreadsheetRaw.ts";
import { SpreadsheetBaseIdentified } from "./ClassBases/SpreadsheetBaseIdentified.ts";
import { SpreadsheetTableValidatorIdentified } from "./SpreadsheetIdentified/SpreadsheetTableValidatorIdentified.ts";
import { TableIdentified } from "./TableIdentified.ts";
import type { GatherDataPrerequisitesProps } from "./TableIdentified/TableColumnResolverIdentified.ts";

export class SpreadsheetIdentified extends SpreadsheetBaseIdentified {
  get schema(): SpreadsheetSchema {
    return new SpreadsheetSchema();
  }
  get raw(): SpreadsheetRaw {
    return new SpreadsheetRaw(this.spreadsheetRawProps);
  }
  get tableValidator(): SpreadsheetTableValidatorIdentified {
    return new SpreadsheetTableValidatorIdentified(
      this.spreadsheetIdentifiedProps,
    );
  }
  get activeSheets(): TableIdentified[] {
    return this.raw.activeSheetGids.map((sheetGid) =>
      this.tableOnSheet(sheetGid),
    );
  }
  get tablesPreppedForFetch(): TableIdentified[] {
    return this._knownTables().filter((table) => table.isPreppedToFetch);
  }

  // The one managed Table the configs record on that sheet.
  tableOnSheet(sheetGid: number): TableIdentified {
    const table = this.schema.loneTableOnGid(sheetGid);
    if (table === undefined) {
      throw new Error(
        `The configs record no Table or several on sheetGid ${sheetGid}; reach a shared sheet's Tables by Table ID.`,
      );
    }
    return this.managedTable(table);
  }
  table(tableId: string): TableIdentified {
    return this.managedTable(TableSchema.fromTableId(tableId));
  }
  // One fetch: the header zone brings every Table on the sheet with its column IDs, and only the ticked one is judged.
  fetchTableWithActionCell(edit: SheetEdit): TableIdentified | undefined {
    if (!this.schema.mayHoldActionCell(edit)) return undefined;
    this.raw.sheet(edit.sheetGid).gatherFetchHeaderZone();
    this.fetchAllGathered();
    const table = this.schema
      .tablesOnGid(edit.sheetGid)
      .map((tableSchema) => this.managedTable(tableSchema))
      .find((managedTable) =>
        managedTable.raw.holdsActionCellAt(
          edit.rowIndexBase0,
          edit.colIndexBase0,
        ),
      );
    if (table === undefined) return undefined;
    this.tableValidator.validateTables([table.schema]);
    table.raw.integrateHeaderZone();
    return table;
  }
  // Judges the Tables the fetch used once it has finalized them all.
  fetchAllGathered({
    shouldIncludeProgrammaticFacts = false,
  }: { shouldIncludeProgrammaticFacts?: boolean } = {}): void {
    this.raw.fetchAllGathered({ shouldIncludeProgrammaticFacts });
    this.tableValidator.validateUsedTables();
  }
  batchUpdateGSheets(): void {
    this.tableValidator.validateTablesForColumnInserts();
    this.raw.batchUpdateGSheets();
  }
  managedTable(table: TableSchema): TableIdentified {
    return new TableIdentified({
      ...this.spreadsheetIdentifiedProps,
      tableId: table.tableId,
      sheetGid: table.sheetGid,
    });
  }
  fetchAllPrepped({
    shouldIncludeProgrammaticFacts = false,
    ...props
  }: GatherDataPrerequisitesProps = {}): void {
    this._ensureGatheringSheetsHaveTables();
    const tablesPreppedForFetch = this.tablesPreppedForFetch;
    for (const table of tablesPreppedForFetch) {
      table.columnResolver.gatherDataPrerequisites(props);
    }
    this.fetchAllGathered({ shouldIncludeProgrammaticFacts });
    for (const table of tablesPreppedForFetch) {
      table.gatherFetchDataPrepped();
    }
    this.fetchAllGathered({ shouldIncludeProgrammaticFacts });
    for (const table of tablesPreppedForFetch) {
      table.clearFetchTargets();
    }
  }

  // A rule or protection fetch is queued on the sheet, but it still needs its Table's column IDs.
  private _ensureGatheringSheetsHaveTables(): void {
    const knownGids = this._knownTables().map((table) => table.sheetGid);
    for (const table of this.raw.activeSheetGids
      .filter((sheetGid) => this.raw.sheet(sheetGid).hasGatheredFetch)
      .filter((sheetGid) => !knownGids.includes(sheetGid))
      .flatMap((sheetGid) => this.schema.tablesOnGid(sheetGid))) {
      this.managedTable(table);
    }
  }
  private _knownTables(): TableIdentified[] {
    return [...this.tablesStateIdentified.keys()].map((tableId) =>
      this.table(tableId),
    );
  }
}

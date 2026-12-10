import { columnConfigsByName } from "../01_SpreadsheetSchema/configReaders/columnConfigsTypes.ts";
import type { ColumnConfigStored } from "../01_SpreadsheetSchema/configReaders/makeConfigs.ts";
import { tableConfigsByTableId } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";

// One Table's columns as the previous configs hold them; a Table new to them has none.
export class PreviousColumnConfigs {
  readonly tableKey: string | undefined;
  readonly columnConfigs: ColumnConfigStored[];
  private readonly columnConfigsByName: Record<string, ColumnConfigStored>;

  constructor(tableId: string) {
    this.tableKey = tableConfigsByTableId().get(tableId)?.tableKey;
    if (this.tableKey === undefined) {
      this.columnConfigsByName = {};
    } else {
      this.columnConfigsByName = columnConfigsByName()[this.tableKey] ?? {};
    }
    this.columnConfigs = Object.values(this.columnConfigsByName);
  }

  get columnIds(): string[] {
    return this.columnConfigs.map(({ columnId }) => columnId);
  }

  // Through the ID, so a renamed header keeps its previous name (ADR 0035).
  columnName(columnId: string): string | undefined {
    return Object.entries(this.columnConfigsByName).find(
      ([, columnConfig]) => columnConfig.columnId === columnId,
    )?.[0];
  }
  // A column new to the configs is required until a later run's configs say otherwise.
  emptyValueAllowed(columnId: string): boolean {
    const previous = this.columnConfigs.find(
      (columnConfig) => columnConfig.columnId === columnId,
    );
    return previous?.emptyValueAllowed ?? false;
  }
}

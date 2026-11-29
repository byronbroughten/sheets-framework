import type { ApiAccessChanges } from "../01_SpreadsheetSchema/configReaders/apiAccessChanges.ts";
import {
  fillRowIdsName,
  type SyncNotice,
  type SyncPlanItem,
} from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import { tableConfigsByTableId } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { dimensionIds } from "../01_SpreadsheetSchema/dimensionIds.ts";
import type { TableDuplicateRowIds } from "../01_SpreadsheetSchema/duplicateRowIds.ts";
import type { TableRaw } from "../02_SpreadsheetRaw/TableRaw.ts";
import { SpreadsheetNamed } from "../04_SpreadsheetNamed/SpreadsheetNamed.ts";
import { SpreadsheetBaseOperator } from "./SpreadsheetBaseOperator.ts";
import { TableConfigsOperator } from "./TableConfigsOperator.ts";

interface IdColumn {
  table: TableRaw;
  tableKey: string;
  colIndex: number;
}

interface BlankIdColumn extends IdColumn {
  idPrefix: string;
  rowIndexes: number[];
}

// An API-access Table with no ID column, as the run plans the one it adds in second place.
export interface PlannedIdColumn {
  tableId: string;
  tableKey: string;
  rowCount: number;
  // Another Table whose range holds the new column's sheet column, so that column isn't hidden.
  sharedWith?: string;
  // The previous configs held an ID column, so a person deleted it.
  isReplacing: boolean;
}

export interface MintedIdColumn extends PlannedIdColumn {
  columnId: string;
  rowIds: string[];
}

// Not SpreadsheetNamed.fillMissingRowIds: that reads the installed configs, and sync fills from the ones it just regenerated.
export class RowIdsOperator extends SpreadsheetBaseOperator {
  get ss(): SpreadsheetNamed {
    return new SpreadsheetNamed(this.spreadsheetNamedProps);
  }
  get tableConfigOperator(): TableConfigsOperator {
    return new TableConfigsOperator(this.operatorProps);
  }
  // Not a claim (#286): a cell holding anything is left alone.
  checkboxPlan(): SyncPlanItem[] {
    return this._columnsLackingCheckbox().map(({ tableKey }) =>
      idPlanItem(tableKey, `add the ${fillRowIdsName} checkbox`),
    );
  }
  addCheckboxes(): this {
    for (const { table, colIndex } of this._columnsLackingCheckbox()) {
      table
        .column(colIndex)
        .headCell("action")
        .updateValue(false)
        .addCheckboxValidation();
    }
    return this;
  }
  // The Table name chip covers the action-row cell above a Table's first column.
  idFirstNotices(): SyncNotice[] {
    return this._liveIdColumns().flatMap(({ tableKey, colIndex }) => {
      if (colIndex !== 0) return [];
      return [{ kind: "idFirst", table: tableKey }];
    });
  }
  // Fetches the live ID columns, so it runs before any write is queued.
  duplicateRowIds(): TableDuplicateRowIds[] {
    const idColumns = this._liveIdColumns();
    for (const { table, colIndex } of idColumns) {
      table.column(colIndex).gatherFetchFull();
    }
    this.ss.identified.fetchAllGathered(true);
    return idColumns.flatMap(({ table, tableKey, colIndex }) => {
      const rowIds = table.column(colIndex).duplicateRowIds();
      if (rowIds.length === 0) return [];
      return [{ table: tableKey, rowIds }];
    });
  }
  // Fetches a granted Table's header row, since a grant's head rows are otherwise read only on a send.
  lackingIdColumns(accessChanges: ApiAccessChanges): PlannedIdColumn[] {
    const { raw } = this.ss;
    const tableIds =
      this.tableConfigOperator.tableIdsApiAccessesAfter(accessChanges);
    const grantedKeys = new Map(
      accessChanges.grants.map(({ tableId, table }) => [tableId, table]),
    );
    for (const tableId of tableIds) {
      if (grantedKeys.has(tableId)) {
        raw.table(tableId).headRow("header").gatherFetchFull();
      }
    }
    this.ss.identified.fetchAllGathered(true);
    const previousConfigs = tableConfigsByTableId();
    return tableIds.flatMap((tableId): PlannedIdColumn[] => {
      const table = raw.table(tableId);
      const tableKey =
        grantedKeys.get(tableId) ?? this.schema.titleToName(table.name);
      if (idColumnOf(table, tableKey) !== undefined) return [];
      return [
        {
          tableId,
          tableKey,
          rowCount: table.dataRowCount,
          sharedWith: sharingTableOf(table),
          isReplacing: previousConfigs.get(tableId)?.hasIdColumn === true,
        },
      ];
    });
  }
  // Minted before any queue, so a dry run's withheld flush and the report carry the same IDs.
  mintIdColumns(planned: PlannedIdColumn[]): MintedIdColumn[] {
    const prefixes = this.tableConfigOperator.idPrefixesByTableId();
    return planned.map((idColumn) => {
      const idPrefix = prefixes.assertIdPrefix(idColumn.tableId);
      return {
        ...idColumn,
        columnId: dimensionIds.col(idPrefix),
        rowIds: Array.from({ length: idColumn.rowCount }, () =>
          dimensionIds.row(idPrefix),
        ),
      };
    });
  }
  // In a flush of its own after the run's other column changes, whose indexes it would shift; only here is the sheet column hidden.
  addIdColumns(minted: MintedIdColumn[]): this {
    const { raw } = this.ss;
    for (const { tableId, columnId, rowIds, sharedWith } of minted) {
      const table = raw.table(tableId);
      const cells = {
        columnId,
        header: this.schema.idHeader,
        hasActionCheckbox: true,
        isHidden: sharedWith === undefined,
        bodyValues: rowIds,
      };
      if (table.columnCount === 1) {
        table.appendColumn(cells);
      } else {
        table.insertColumn(1, cells);
      }
    }
    return this;
  }
  // Planned from the fresh configs.
  fillPlan(): SyncPlanItem[] {
    return this._blankIdColumns().map((column) => fillPlanItem(column));
  }
  // Queues the minted IDs unflushed, so the caller's flush is the fill's own send.
  fillBlankIds(): SyncPlanItem[] {
    const items: SyncPlanItem[] = [];
    for (const column of this._blankIdColumns()) {
      items.push(fillPlanItem(column, mintRowIds(column)));
    }
    return items;
  }
  private _blankIdColumns(): BlankIdColumn[] {
    const idColumns = this._freshIdColumns();
    for (const { table, colIndex } of idColumns) {
      table.column(colIndex).gatherFetchFull();
    }
    this.ss.identified.fetchAllGathered(true);
    return idColumns.flatMap((idColumn): BlankIdColumn[] => {
      const column = idColumn.table.column(idColumn.colIndex);
      const rowIndexes = column.cellIndexesFull.filter(
        (rowIndex) => column.valueOrEmpty(rowIndex) === "",
      );
      if (rowIndexes.length === 0) return [];
      return [{ ...idColumn, rowIndexes }];
    });
  }
  private _freshIdColumns(): (IdColumn & { idPrefix: string })[] {
    const { raw } = this.ss;
    return Object.entries(this.tableConfigOperator.newTableConfigs()).flatMap(
      ([tableKey, { tableId, idPrefix, hasIdColumn }]) => {
        if (!hasIdColumn) return [];
        const idColumn = idColumnOf(raw.table(tableId), tableKey);
        if (idColumn === undefined) {
          throw new Error(`Table "${tableKey}" has no ID column to fill.`);
        }
        return [{ ...idColumn, idPrefix }];
      },
    );
  }
  private _columnsLackingCheckbox(): IdColumn[] {
    return this._liveIdColumns().filter(
      ({ table, colIndex }) =>
        table.column(colIndex).headCell("action").valueOrEmpty() === "",
    );
  }
  private _liveIdColumns(): IdColumn[] {
    const { raw } = this.ss;
    return this.tableConfigOperator
      .tableIdsApiAccesses()
      .flatMap((tableId): IdColumn[] => {
        const table = raw.table(tableId);
        const idColumn = idColumnOf(table, this.schema.titleToName(table.name));
        if (idColumn === undefined) return [];
        return [idColumn];
      });
  }
}

const idColumnName = "id";

function idPlanItem(tableKey: string, what: string): SyncPlanItem {
  return {
    subject: { table: tableKey, column: idColumnName },
    what,
    effects: [],
  };
}

export const idColumnLines = {
  planItems(idColumns: PlannedIdColumn[] | MintedIdColumn[]): SyncPlanItem[] {
    return idColumns.map((idColumn) => idColumnLines.planItem(idColumn));
  },
  planItem(idColumn: PlannedIdColumn | MintedIdColumn): SyncPlanItem {
    const { rowCount, sharedWith } = idColumn;
    const count = `${rowCount} row ${rowCount === 1 ? "ID" : "IDs"}`;
    const listed =
      "rowIds" in idColumn ? `: ${idColumn.rowIds.join(", ")}` : "";
    const hide =
      sharedWith === undefined
        ? "and hide its sheet column"
        : `leaving its sheet column shown, since ${sharedWith} shares it`;
    return idPlanItem(
      idColumn.tableKey,
      `add an ID column in second place, with its ${fillRowIdsName} checkbox, filling ${count}${listed}, ${hide}`,
    );
  },
  notices(idColumns: PlannedIdColumn[]): SyncNotice[] {
    return idColumns.flatMap(({ tableKey, isReplacing }): SyncNotice[] => {
      if (!isReplacing) return [];
      return [{ kind: "idColumnReplaced", table: tableKey }];
    });
  },
};

// Another Table's range holding the sheet column the ID column takes, before the insert.
function sharingTableOf(table: TableRaw): string | undefined {
  const sheetColIndex = table.startColumnIndex + 1;
  return table.neighbourTables.find(
    (other) =>
      other.startColumnIndex <= sheetColIndex &&
      sheetColIndex < other.startColumnIndex + other.columnCount,
  )?.name;
}

function fillPlanItem(
  { tableKey, rowIndexes }: BlankIdColumn,
  rowIds?: string[],
): SyncPlanItem {
  const count = `${rowIndexes.length} blank ${rowIndexes.length === 1 ? "ID" : "IDs"}`;
  const listed = rowIds === undefined ? "" : `: ${rowIds.join(", ")}`;
  return idPlanItem(tableKey, `fill ${count}${listed}`);
}

function mintRowIds({
  table,
  colIndex,
  idPrefix,
  rowIndexes,
}: BlankIdColumn): string[] {
  const column = table.column(colIndex);
  const rowIds: string[] = [];
  for (const rowIndex of rowIndexes) {
    const rowId = dimensionIds.row(idPrefix);
    column.updateValue(rowIndex, rowId);
    rowIds.push(rowId);
  }
  return rowIds;
}

function idColumnOf(table: TableRaw, tableKey: string): IdColumn | undefined {
  const colIndex = table.fullTableColIndexes.find(
    (index) => table.column(index).profile.isIdColumn,
  );
  if (colIndex === undefined) return undefined;
  return { table, tableKey, colIndex };
}

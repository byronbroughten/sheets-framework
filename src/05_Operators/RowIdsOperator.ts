import { Arr } from "@byronbroughten/utils/arr";
import { Val } from "@byronbroughten/utils/val";

import { SheetIndex } from "../00_Source/RawSource/SheetIndex.ts";
import type {
  ApiAccessChanges,
  ApiAccessGrant,
} from "../01_SpreadsheetSchema/configReaders/apiAccessChanges.ts";
import {
  fillRowIdsName,
  type SyncIdColumnGoneNotice,
  type SyncIdColumnNotHiddenNotice,
  type SyncNotice,
  type SyncPlanItem,
} from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import { tableConfigsByTableId } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { dimensionIds } from "../01_SpreadsheetSchema/dimensionIds.ts";
import { tableLayout } from "../01_SpreadsheetSchema/tableLayout.ts";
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

// A Table the run gives an ID column, by its Table ID and codebase name.
export interface IdColumnInsert {
  tableId: string;
  table: string;
}

// An insert with its column ID and its row IDs, minted before the send.
export interface MintedIdColumn extends IdColumnInsert {
  columnId: string;
  rowIds: string[];
}

// Second, whatever the first column is (ADR 0036).
const idColIndex = 1;

// Not SpreadsheetNamed.fillMissingRowIds: that reads the installed configs, and sync fills from the ones its live read and access changes give.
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
  idColumnGoneNotices(inserts: IdColumnInsert[]): SyncIdColumnGoneNotice[] {
    return inserts
      .filter(({ tableId }) => this.tableConfigOperator.idColumnIsGone(tableId))
      .map(({ table }) => ({ kind: "idColumnGone", table }));
  }
  fillPlan(): SyncPlanItem[] {
    return this._blankIdColumns().map((column) => fillPlanItem(column));
  }
  // Queues the minted IDs unflushed, so they ride the caller's next flush.
  fillBlankIds(): SyncPlanItem[] {
    const items: SyncPlanItem[] = [];
    for (const column of this._blankIdColumns()) {
      items.push(fillPlanItem(column, mintRowIds(column)));
    }
    return items;
  }
  // Every API-access Table has an ID column, so one kept or granted this run without one gets it.
  idColumnInserts({
    grants,
    revokedTableIds,
  }: ApiAccessChanges): IdColumnInsert[] {
    const kept = this._keptApiAccessTables(revokedTableIds);
    return [...kept, ...this._fetchedGrants(grants)].filter(
      ({ tableId }) => !this.tableConfigOperator.hasLiveIdHeader(tableId),
    );
  }
  // Read before the access changes are recorded, so these are the previous configs' Tables; the live read fetched their head rows.
  private _keptApiAccessTables(revokedTableIds: string[]): IdColumnInsert[] {
    const revoked = new Set(revokedTableIds);
    const configsByTableId = tableConfigsByTableId();
    return this.tableConfigOperator
      .tableIdsApiAccesses()
      .flatMap((tableId): IdColumnInsert[] => {
        if (revoked.has(tableId)) return [];
        const { tableKey } = Val.assert(
          configsByTableId.get(tableId),
          `the configs' Table ${tableId}`,
        );
        return [{ tableId, table: tableKey }];
      });
  }
  // Read during the live read, since a granted Table's head rows are otherwise fetched only on a send.
  private _fetchedGrants(grants: ApiAccessGrant[]): ApiAccessGrant[] {
    const { raw } = this.ss;
    const granted = grants.filter(({ tableId }) =>
      raw.tableIdIsActive(tableId),
    );
    for (const { tableId } of granted) {
      raw.table(tableId).headRow("header").gatherFetchFull();
    }
    this.ss.identified.fetchAllGathered(true);
    return granted;
  }
  idColumnPlan(inserts: IdColumnInsert[]): SyncPlanItem[] {
    return inserts.flatMap(({ tableId, table }) =>
      idColumnPlanItems({
        tableKey: table,
        rowIndexes: this.ss.raw.table(tableId).rowIndexesFull,
      }),
    );
  }
  // After the access changes are recorded, which give a granted Table its ID prefix.
  mintIdColumns(inserts: IdColumnInsert[]): MintedIdColumn[] {
    const idPrefixesByTableId = this.tableConfigOperator.idPrefixesByTableId();
    return inserts.map((insert) => {
      const idPrefix = idPrefixesByTableId.assertIdPrefix(insert.tableId);
      return {
        ...insert,
        columnId: dimensionIds.col(idPrefix),
        rowIds: this.ss.raw
          .table(insert.tableId)
          .rowIndexesFull.map(() => dimensionIds.row(idPrefix)),
      };
    });
  }
  mintedIdColumnPlan(minted: MintedIdColumn[]): SyncPlanItem[] {
    return minted.flatMap(({ table, rowIds }) =>
      idColumnPlanItems(
        { tableKey: table, rowIndexes: Arr.indexesFromUntil(0, rowIds.length) },
        rowIds,
      ),
    );
  }
  // Each insert flushes alone on its Table; a one-column Table has no inside to insert at, so it appends.
  insertIdColumns(minted: MintedIdColumn[]): this {
    for (const { tableId, columnId } of minted) {
      const table = this.ss.raw.table(tableId);
      const headCells = { columnId, header: this.schema.idHeader };
      if (table.columnCount > idColIndex) {
        table.insertColumn(idColIndex, headCells);
      } else {
        table.appendColumn(headCells);
      }
    }
    return this;
  }
  // After the inserts land: the new column is known blank, so it fills every row with no read.
  fillIdColumns(minted: MintedIdColumn[]): this {
    for (const { tableId, rowIds } of minted) {
      const column = this.ss.raw.table(tableId).column(idColIndex);
      column.headCell("action").updateValue(false).addCheckboxValidation();
      for (const [rowIndex, rowId] of rowIds.entries()) {
        column.updateValue(rowIndex, rowId);
      }
    }
    return this;
  }
  // Beside the fill, after the inserts land: a hide is addressed on the sheet, and they have settled each Table's columns.
  hideIdColumns(minted: MintedIdColumn[]): SyncIdColumnNotHiddenNotice[] {
    return minted.flatMap(
      ({ tableId, table }): SyncIdColumnNotHiddenNotice[] => {
        const { startColumnIndex, sheet } = this.ss.raw.table(tableId);
        const columnIndex = SheetIndex.col(startColumnIndex + idColIndex);
        const sharedWith = sheet.tableIds
          .filter((otherId) => otherId !== tableId)
          .map((otherId) => sheet.table(otherId))
          .filter((other) => other.coversSheetColumn(columnIndex))
          .map((other) => this.schema.titleToName(other.name));
        if (sharedWith.length > 0) {
          return [{ kind: "idColumnNotHidden", table, sharedWith }];
        }
        sheet.queueHideColumn(columnIndex);
        return [];
      },
    );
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
  // Prefixes from the new configs, whose name and prefix checks stop a clashing grant before the flush.
  private _freshIdColumns(): (IdColumn & { idPrefix: string })[] {
    const tableConfigs = this.tableConfigOperator.newTableConfigs();
    return this._liveIdColumns().map((idColumn) => {
      const { tableKey } = idColumn;
      const { idPrefix } = Val.assert(
        tableConfigs[tableKey],
        `the new configs' Table ${tableKey}`,
      );
      return { ...idColumn, idPrefix };
    });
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

const { idColumnName } = tableLayout;

function idPlanItem(tableKey: string, what: string): SyncPlanItem {
  return {
    subject: { table: tableKey, column: idColumnName },
    what,
    effects: [],
  };
}

function fillPlanItem(
  { tableKey, rowIndexes }: Pick<BlankIdColumn, "tableKey" | "rowIndexes">,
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

function idColumnPlanItems(
  fill: Pick<BlankIdColumn, "tableKey" | "rowIndexes">,
  rowIds?: string[],
): SyncPlanItem[] {
  return [
    idPlanItem(fill.tableKey, "insert, second in the Table"),
    fillPlanItem(fill, rowIds),
  ];
}

function idColumnOf(table: TableRaw, tableKey: string): IdColumn | undefined {
  const colIndex = table.fullTableColIndexes.find(
    (index) => table.column(index).profile.isIdColumn,
  );
  if (colIndex === undefined) return undefined;
  return { table, tableKey, colIndex };
}

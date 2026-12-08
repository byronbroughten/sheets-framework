import { Arr } from "@byronbroughten/utils/arr";
import { Val } from "@byronbroughten/utils/val";

import type { DropdownStyleReset } from "../00_Source/RawSource/RawSource.ts";
import type {
  ApiAccessChanges,
  ApiAccessGrant,
} from "../01_SpreadsheetSchema/configReaders/apiAccessChanges.ts";
import { columnNameOfHeader } from "../01_SpreadsheetSchema/configReaders/columnConfigsTypes.ts";
import {
  fillRowIdsName,
  type SyncDuplicateRowIds,
  type SyncIdColumnGoneNotice,
  type SyncIdColumnNotHiddenNotice,
  type SyncNotice,
  type SyncPlanEffect,
  type SyncPlanItem,
  type SyncSharedRowId,
} from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import {
  previousAnchorTableIdOf,
  tableConfigsByTableId,
} from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import type { TablePairing } from "../01_SpreadsheetSchema/configReaders/tablePairings.ts";
import { dimensionIds } from "../01_SpreadsheetSchema/dimensionIds.ts";
import { tableLayout } from "../01_SpreadsheetSchema/tableLayout.ts";
import type { TableRaw } from "../02_SpreadsheetRaw/TableRaw.ts";
import { SpreadsheetNamed } from "../04_SpreadsheetNamed/SpreadsheetNamed.ts";
import { SpreadsheetBaseOperator } from "./SpreadsheetBaseOperator.ts";
import { TableConfigsOperator } from "./TableConfigsOperator.ts";

export interface IdColumn {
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
  // What the insert's plan line lists: the dropdowns typing the new column resets.
  effects: SyncPlanEffect[];
}

type IdColumnTable = Omit<IdColumnInsert, "effects">;

export interface IdColumnInsertsProps extends ApiAccessChanges {
  dropdownStyleReset: DropdownStyleReset;
}

// An insert with its column ID and its row IDs, minted before the send.
export interface MintedIdColumn extends IdColumnInsert {
  columnId: string;
  rowIds: string[];
}

// A Table's shared row IDs, with what tells whether a run touches it.
export interface DuplicateRowIds {
  tableId: string;
  sheetGid: number;
  table: string;
  shared: SyncSharedRowId[];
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
  // The run's one read of the ID columns, before planning, so the duplicate check and the fill share it.
  fetchIdColumns(grants: ApiAccessGrant[]): this {
    this._fetchGrantedHeaders(grants);
    for (const { table, colIndex } of this._idColumnsWithGrants(grants)) {
      table.column(colIndex).gatherFetchFull();
    }
    this.ss.identified.fetchAllGathered(true);
    return this;
  }
  // Read during the live read, since a granted Table's head rows are otherwise fetched only on a send.
  private _fetchGrantedHeaders(grants: ApiAccessGrant[]): void {
    for (const { tableId } of this._activeGrants(grants)) {
      this.ss.raw.table(tableId).headRow("header").gatherFetchFull();
    }
    this.ss.identified.fetchAllGathered(true);
  }
  // Each API-access Table with rows sharing a row ID, one granted this run included; a blank ID is the fill's, never shared.
  duplicateRowIds(grants: ApiAccessGrant[]): DuplicateRowIds[] {
    return this._idColumnsWithGrants(grants).flatMap(tableDuplicateRowIds);
  }
  // Every API-access Table but a companion has an ID column, so one kept or granted this run without one gets it.
  idColumnInserts({
    grants,
    revokedTableIds,
    pairings,
    dropdownStyleReset,
  }: IdColumnInsertsProps): IdColumnInsert[] {
    const kept = this._keptApiAccessTables(revokedTableIds);
    return [...kept, ...this._activeGrants(grants)]
      .filter(
        ({ tableId }) =>
          !isCompanion(tableId, pairings) &&
          !this.tableConfigOperator.hasLiveIdHeader(tableId),
      )
      .map(({ tableId, table }) => ({
        tableId,
        table,
        effects: this._dropdownResetEffects(tableId, dropdownStyleReset),
      }));
  }
  private _dropdownResetEffects(
    tableId: string,
    setting: DropdownStyleReset,
  ): SyncPlanEffect[] {
    const table = this.ss.raw.table(tableId);
    const columns = table.columnProperties
      .filter(({ columnType }) => columnType === "DROPDOWN")
      .map(({ columnIndex }) =>
        columnNameOfHeader(table.column(columnIndex).profile.header),
      );
    if (columns.length === 0) return [];
    return [{ kind: "dropdownReset", columns, setting }];
  }
  // Read before the access changes are recorded, so these are the previous configs' Tables; the live read fetched their head rows.
  private _keptApiAccessTables(revokedTableIds: string[]): IdColumnTable[] {
    const revoked = new Set(revokedTableIds);
    const configsByTableId = tableConfigsByTableId();
    return this.tableConfigOperator
      .tableIdsApiAccesses()
      .flatMap((tableId): IdColumnTable[] => {
        if (revoked.has(tableId)) return [];
        const { tableKey } = Val.assert(
          configsByTableId.get(tableId),
          `the configs' Table ${tableId}`,
        );
        return [{ tableId, table: tableKey }];
      });
  }
  private _activeGrants(grants: ApiAccessGrant[]): ApiAccessGrant[] {
    return grants.filter(({ tableId }) => this.ss.raw.tableIdIsActive(tableId));
  }
  idColumnPlan(inserts: IdColumnInsert[]): SyncPlanItem[] {
    return inserts.flatMap(({ tableId, table, effects }) =>
      idColumnPlanItems({
        tableKey: table,
        rowIndexes: this.ss.raw.table(tableId).rowIndexesFull,
        effects,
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
    return minted.flatMap(({ table, rowIds, effects }) =>
      idColumnPlanItems(
        {
          tableKey: table,
          rowIndexes: Arr.indexesFromUntil(0, rowIds.length),
          effects,
        },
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
  // An insert takes no column type. Setting one resends the Table's whole column list, which resets its dropdowns' style.
  typeIdColumns(minted: MintedIdColumn[]): this {
    for (const { tableId } of minted) {
      this.ss.raw
        .table(tableId)
        .rebuildColumnProperties()
        .column(idColIndex)
        .updateColumnType(tableLayout.idColumnType);
    }
    return this;
  }
  // Beside the fill, after the inserts land: a hide is addressed on the sheet, and they have settled each Table's columns.
  hideIdColumns(minted: MintedIdColumn[]): SyncIdColumnNotHiddenNotice[] {
    const notices: SyncIdColumnNotHiddenNotice[] = [];
    for (const { tableId, table } of minted) {
      const { origin, sheet } = this.ss.raw.table(tableId);
      const columnIndex = origin.sheetColIndex(idColIndex);
      const sharedWith = sheet
        .tablesCoveringColumn(columnIndex)
        .filter((covering) => covering.tableId !== tableId)
        .map((other) => this.schema.titleToName(other.name));
      if (sharedWith.length > 0) {
        notices.push({ kind: "idColumnNotHidden", table, sharedWith });
      } else {
        sheet.hideColumn(columnIndex);
      }
    }
    return notices;
  }
  // From fetchIdColumns' read.
  private _blankIdColumns(): BlankIdColumn[] {
    return this._freshIdColumns().flatMap((idColumn): BlankIdColumn[] => {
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
  // Before the access changes are recorded, so the live ID columns leave the grants out.
  private _idColumnsWithGrants(grants: ApiAccessGrant[]): IdColumn[] {
    return [
      ...this._liveIdColumns(),
      ...this._idColumnsOf(
        this._activeGrants(grants).map(({ tableId }) => tableId),
      ),
    ];
  }
  private _liveIdColumns(): IdColumn[] {
    return this._idColumnsOf(this.tableConfigOperator.tableIdsApiAccesses());
  }
  private _idColumnsOf(tableIds: string[]): IdColumn[] {
    const { raw } = this.ss;
    return tableIds.flatMap((tableId): IdColumn[] => {
      const table = raw.table(tableId);
      const idColumn = idColumnOf(table, this.schema.titleToName(table.name));
      if (idColumn === undefined) return [];
      return [idColumn];
    });
  }
}

const { idColumnName } = tableLayout;

// This send's pairing or the previous configs': a pairing riding beside its companion's grant isn't recorded yet.
function isCompanion(tableId: string, pairings: TablePairing[]): boolean {
  return (
    pairings.some(({ companionTableId }) => companionTableId === tableId) ||
    previousAnchorTableIdOf(tableId) !== undefined
  );
}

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

// One Table's entry for the duplicate check, empty when no two rows share an ID; a chore's send runs it too.
export function tableDuplicateRowIds(idColumn: IdColumn): DuplicateRowIds[] {
  const shared = sharedRowIds(idColumn);
  if (shared.length === 0) return [];
  const { tableId, sheetGid } = idColumn.table;
  return [{ tableId, sheetGid, table: idColumn.tableKey, shared }];
}

// The run result's entry for one Table's duplicates: sync's stop or notice, or a chore send's stop.
export function duplicateRowIdsEntry({
  table,
  shared,
}: DuplicateRowIds): SyncDuplicateRowIds {
  return { kind: "duplicateRowIds", table, shared };
}

function sharedRowIds({ table, colIndex }: IdColumn): SyncSharedRowId[] {
  const column = table.column(colIndex);
  const sheetRowsById = new Map<string, number[]>();
  for (const rowIndex of column.cellIndexesFull) {
    const rowId = String(column.valueOrEmpty(rowIndex));
    if (rowId === "") continue;
    const sheetRows = sheetRowsById.get(rowId) ?? [];
    sheetRowsById.set(rowId, [...sheetRows, table.origin.rowNumber(rowIndex)]);
  }
  return [...sheetRowsById]
    .filter(([, sheetRows]) => sheetRows.length > 1)
    .map(([rowId, sheetRows]) => ({ rowId, sheetRows }));
}

function idColumnPlanItems(
  fill: Pick<BlankIdColumn, "tableKey" | "rowIndexes"> &
    Pick<IdColumnInsert, "effects">,
  rowIds?: string[],
): SyncPlanItem[] {
  return [
    {
      ...idPlanItem(fill.tableKey, "insert, second in the Table"),
      effects: fill.effects,
    },
    fillPlanItem(fill, rowIds),
  ];
}

// The Table's live ID column, found by its header; undefined when the sheet has none.
export function idColumnOf(
  table: TableRaw,
  tableKey: string,
): IdColumn | undefined {
  const colIndex = table.fullTableColIndexes.find(
    (index) => table.column(index).profile.isIdColumn,
  );
  if (colIndex === undefined) return undefined;
  return { table, tableKey, colIndex };
}

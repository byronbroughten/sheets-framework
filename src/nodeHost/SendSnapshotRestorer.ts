import type { GoogleRequest } from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import {
  HttpSpreadsheet,
  type HttpSpreadsheetProps,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import {
  defaultDropdownStyleReset,
  type DropdownStyleReset,
} from "../00_Source/RawSource/RawSource.ts";
import type { SyncSharedRowId } from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import type {
  SnapshotColumnPlace,
  SnapshotColumnTypeTrait,
  SnapshotEmptyValueAllowedTrait,
  SnapshotTrait,
} from "../01_SpreadsheetSchema/snapshotTraits.ts";
import {
  type ChangedCell,
  type ColumnLabel,
  type HomelessRow,
} from "./SendSnapshotRestorer/SnapshotColumnRestorer.ts";
import { SnapshotCurrentTabs } from "./SendSnapshotRestorer/SnapshotCurrentTabs.ts";
import type { SendSnapshot, SnapshotColumn } from "./SendSnapshotTaker.ts";
import { columnTypeTraits, restoreTrait } from "./snapshotTraitHandlings.ts";

export interface SendSnapshotRestorerProps extends HttpSpreadsheetProps {
  snapshot: SendSnapshot;
  // Undefined when the app sets none.
  dropdownStyleReset?: DropdownStyleReset | undefined;
}

export interface RestoredColumn extends ColumnLabel {
  rowCount: number;
}

export interface SnapshotRestore {
  kind: "restored";
  restoredColumns: RestoredColumn[];
  // Columns the send deleted and the restore recreated, with no column type, validation or format of their own.
  recreatedColumns: SnapshotColumn[];
  goneColumns: SnapshotColumn[];
  homelessRows: HomelessRow[];
  // The traits put back; one already back as it was is in neither these lists nor left.
  restoredTraits: SnapshotTrait[];
  goneTraits: SnapshotTrait[];
  // What changed since the send, which a restore leaving it left as it is.
  left: ChangedSinceSend;
  // Under "ask", each type and rule left as it is, since writing it would reset a dropdown's style.
  dropdownResets: SnapshotColumnTypeTrait[];
}

// The parts a restore would write that changed since the send: cells, traits, and rows whose formula changed since a send's fill.
export interface ChangedSinceSend {
  cells: ChangedCell[];
  traits: SnapshotTrait[];
  formulaRows: ChangedCell[];
}

// Rows one Table's restore would write that share a row ID now.
export interface TableSharedRowIds {
  table: string;
  shared: SyncSharedRowId[];
}

interface ColumnSharedRowIds {
  column: SnapshotColumnPlace;
  shared: SyncSharedRowId[];
}

// The traits a restore puts back off the sheet, each checked by the host against the file holding it now; one already back is in neither list.
export interface CheckedFileTraits {
  restorable: SnapshotEmptyValueAllowedTrait[];
  changed: SnapshotEmptyValueAllowedTrait[];
}

// A refused restore, which wrote nothing.
export type RestoreRefusal =
  | { kind: "sharedRowIds"; tables: TableSharedRowIds[] }
  | {
      kind: "leavableParts";
      changed: ChangedSinceSend;
      dropdownResets: SnapshotColumnTypeTrait[];
    };

// Puts a send's snapshot back: each saved column by its column ID, a deleted one recreated first, each saved row onto the row that holds its row ID now.
export class SendSnapshotRestorer {
  static init(props: SendSnapshotRestorerProps): SendSnapshotRestorer {
    return new SendSnapshotRestorer(props);
  }

  private spreadsheet: HttpSpreadsheet;
  private snapshot: SendSnapshot;
  private dropdownStyleReset: DropdownStyleReset;

  constructor(props: SendSnapshotRestorerProps) {
    this.spreadsheet = HttpSpreadsheet.init(props);
    this.snapshot = props.snapshot;
    this.dropdownStyleReset =
      props.dropdownStyleReset ?? defaultDropdownStyleReset;
  }

  // Refuses, writing nothing, where rows it would write share a row ID, or, unless it leaves changed parts as they are, where a cell or trait it would write changed since the send.
  // The host writes fileTraits' restorable ones only once this returns restored, so a refusal writes neither the sheet nor the file.
  restore(
    shouldLeaveChanged: boolean,
    fileTraits: CheckedFileTraits,
  ): SnapshotRestore | RestoreRefusal {
    const tabsNow = SnapshotCurrentTabs.read({
      spreadsheet: this.spreadsheet,
      snapshot: this.snapshot,
    });
    const { tabs, requests, columns: recreatedColumns } = tabsNow.recreated();
    const restoredColumns: RestoredColumn[] = [];
    const goneColumns: SnapshotColumn[] = [];
    const homelessRows: HomelessRow[] = [];
    const changedCells: ChangedCell[] = [];
    const sharedRowIds: ColumnSharedRowIds[] = [];
    for (const column of this.snapshot.columns) {
      const restorer = tabs.columnRestorer(column);
      if (restorer === undefined) {
        goneColumns.push(column);
        continue;
      }
      const restored = restorer.restore();
      homelessRows.push(...restored.homelessRows);
      changedCells.push(...restored.changedCells);
      sharedRowIds.push({ column, shared: restored.sharedRowIds });
      requests.push(...restored.requests);
      const { tabTitle, header } = column;
      restoredColumns.push({ tabTitle, header, rowCount: restored.rowCount });
    }
    const restoredTraits: SnapshotTrait[] = [...fileTraits.restorable];
    const goneTraits: SnapshotTrait[] = [];
    const changedTraits: SnapshotTrait[] = [...fileTraits.changed];
    const changedFormulaRows: ChangedCell[] = [];
    const formatRequests = new Map<SnapshotTrait, GoogleRequest[]>();
    for (const trait of this.snapshot.traits) {
      const restored = restoreTrait(trait, tabs);
      if (restored.kind === "gone") {
        goneTraits.push(trait);
      } else if (restored.kind === "changed") {
        changedTraits.push(trait);
      } else if (restored.kind === "sharedRowIds") {
        sharedRowIds.push({ column: trait, shared: restored.shared });
      } else if (restored.kind === "restored") {
        restoredTraits.push(trait);
        requests.push(...restored.requests);
        formatRequests.set(trait, restored.formatRequests);
      } else if (restored.kind === "filled") {
        if (restored.requests.length > 0) restoredTraits.push(trait);
        requests.push(...restored.requests);
        changedFormulaRows.push(...restored.changedRows);
      }
    }
    const dropdownResets = this._dropdownResets(tabs, restoredTraits);
    const resetTraits = new Set<SnapshotTrait>(dropdownResets);
    const writtenTraits = restoredTraits.filter(
      (trait) => !resetTraits.has(trait),
    );
    requests.push(...tabs.columnPropertiesWrites(writtenTraits));
    // After the types, in case a type write changes number formats.
    requests.push(
      ...writtenTraits.flatMap((trait) => formatRequests.get(trait) ?? []),
    );
    const tables = tablesSharingRowIds(sharedRowIds);
    if (tables.length > 0) return { kind: "sharedRowIds", tables };
    const changed: ChangedSinceSend = {
      cells: changedCells,
      traits: changedTraits,
      formulaRows: changedFormulaRows,
    };
    const hasLeavableParts =
      changedCells.length > 0 ||
      changedTraits.length > 0 ||
      changedFormulaRows.length > 0 ||
      dropdownResets.length > 0;
    if (hasLeavableParts && !shouldLeaveChanged) {
      return { kind: "leavableParts", changed, dropdownResets };
    }
    if (requests.length > 0) {
      // Past the entered-data gate: a restore undoes a send the gate already held.
      this.spreadsheet.batchUpdate(requests);
    }
    return {
      kind: "restored",
      restoredColumns,
      recreatedColumns,
      goneColumns,
      homelessRows,
      restoredTraits: writtenTraits,
      goneTraits,
      left: changed,
      dropdownResets,
    };
  }

  // Under "ask", each restored type and rule of a Table whose column-properties write would carry a dropdown, which the snapshot can't give back its style.
  private _dropdownResets(
    tabs: SnapshotCurrentTabs,
    restoredTraits: SnapshotTrait[],
  ): SnapshotColumnTypeTrait[] {
    if (this.dropdownStyleReset === "allow") return [];
    const tableIds = tabs.dropdownTableIds(restoredTraits);
    return columnTypeTraits(restoredTraits).filter(({ tableId }) =>
      tableIds.has(tableId),
    );
  }
}

// One entry per Table and row ID, though each of the Table's columns finds it.
function tablesSharingRowIds(
  byColumn: ColumnSharedRowIds[],
): TableSharedRowIds[] {
  const byTableId = byColumn.reduce((tables, { column, shared }) => {
    const entry = tables.get(column.tableId) ?? {
      table: column.table,
      shared: [],
    };
    const known = new Set(entry.shared.map(({ rowId }) => rowId));
    entry.shared.push(...shared.filter(({ rowId }) => !known.has(rowId)));
    if (entry.shared.length > 0) tables.set(column.tableId, entry);
    return tables;
  }, new Map<string, TableSharedRowIds>());
  return [...byTableId.values()];
}

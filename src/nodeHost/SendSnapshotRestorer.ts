import {
  HttpSpreadsheet,
  type HttpSpreadsheetProps,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type { SyncSharedRowId } from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import {
  type ChangedCell,
  type ColumnLabel,
  type HomelessRow,
} from "./SendSnapshotRestorer/SnapshotColumnRestorer.ts";
import { SnapshotCurrentTabs } from "./SendSnapshotRestorer/SnapshotCurrentTabs.ts";
import type { SendSnapshot, SnapshotColumn } from "./SendSnapshotTaker.ts";

export interface SendSnapshotRestorerProps extends HttpSpreadsheetProps {
  snapshot: SendSnapshot;
}

export interface RestoredColumn extends ColumnLabel {
  rowCount: number;
}

// leaveChanged restores every cell unchanged since the send and leaves the changed ones as they are.
export interface SnapshotRestoreOptions {
  leaveChanged: boolean;
}

export interface SnapshotRestore {
  kind: "restored";
  restoredColumns: RestoredColumn[];
  // Columns the send deleted and the restore recreated, with no column type, validation or format of their own.
  recreatedColumns: SnapshotColumn[];
  goneColumns: SnapshotColumn[];
  homelessRows: HomelessRow[];
  // The cells changed since the send that leaveChanged left as they are.
  leftCells: ChangedCell[];
}

// Rows one Table's restore would write that share a row ID now.
export interface TableSharedRowIds {
  table: string;
  shared: SyncSharedRowId[];
}

interface ColumnSharedRowIds {
  column: SnapshotColumn;
  shared: SyncSharedRowId[];
}

// A refused restore, which wrote nothing.
export type RestoreRefusal =
  | { kind: "sharedRowIds"; tables: TableSharedRowIds[] }
  | { kind: "changedCells"; cells: ChangedCell[] };

// Puts a send's snapshot back: each saved column by its column ID, a deleted one recreated first, each saved row onto the row that holds its row ID now.
export class SendSnapshotRestorer {
  private spreadsheet: HttpSpreadsheet;
  private snapshot: SendSnapshot;
  constructor(props: SendSnapshotRestorerProps) {
    this.spreadsheet = HttpSpreadsheet.init(props);
    this.snapshot = props.snapshot;
  }
  static init(props: SendSnapshotRestorerProps): SendSnapshotRestorer {
    return new SendSnapshotRestorer(props);
  }
  // Refuses, writing nothing, where rows it would write share a row ID, or, unless leaveChanged, where a cell it would write changed since the send.
  restore({
    leaveChanged,
  }: SnapshotRestoreOptions): SnapshotRestore | RestoreRefusal {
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
    const tables = tablesSharingRowIds(sharedRowIds);
    if (tables.length > 0) return { kind: "sharedRowIds", tables };
    if (changedCells.length > 0 && !leaveChanged) {
      return { kind: "changedCells", cells: changedCells };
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
      leftCells: changedCells,
    };
  }
}

// One entry per Table and row ID, though each of the Table's saved columns finds it.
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

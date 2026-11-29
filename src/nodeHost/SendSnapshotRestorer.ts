import {
  HttpSpreadsheet,
  type HttpSpreadsheetProps,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type {
  ColumnLabel,
  DuplicateRowId,
  HomelessRow,
  SnapshotColumnRestorer,
} from "./SendSnapshotRestorer/SnapshotColumnRestorer.ts";
import { SnapshotCurrentTabs } from "./SendSnapshotRestorer/SnapshotCurrentTabs.ts";
import type { SendSnapshot, SnapshotColumn } from "./SendSnapshotTaker.ts";

export interface SendSnapshotRestorerProps extends HttpSpreadsheetProps {
  snapshot: SendSnapshot;
}

interface ColumnRestore {
  column: SnapshotColumn;
  restorer: SnapshotColumnRestorer;
}

export interface RestoredColumn extends ColumnLabel {
  rowCount: number;
}

export type SnapshotRestore =
  | { kind: "stopped"; duplicateRowIds: DuplicateRowId[] }
  | {
      kind: "restored";
      restoredColumns: RestoredColumn[];
      // Columns the send deleted and the restore recreated, with no column type, validation or format of their own.
      recreatedColumns: SnapshotColumn[];
      goneColumns: SnapshotColumn[];
      homelessRows: HomelessRow[];
    };

// Puts a send's snapshot back: each saved column by its column ID, a deleted one recreated first, each cell onto the row holding its row ID.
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
  // Writes nothing when rows it would write share a row ID, since a value could land on the wrong one.
  restore(): SnapshotRestore {
    const {
      tabs,
      requests,
      columns: recreatedColumns,
    } = SnapshotCurrentTabs.read({
      spreadsheet: this.spreadsheet,
      snapshot: this.snapshot,
    }).recreated();
    const goneColumns: SnapshotColumn[] = [];
    const restorers: ColumnRestore[] = [];
    for (const column of this.snapshot.columns) {
      const restorer = tabs.columnRestorer(column);
      if (restorer === undefined) {
        goneColumns.push(column);
      } else {
        restorers.push({ column, restorer });
      }
    }
    // Once per row ID, though several of its saved columns would write that row.
    const duplicateRowIds = [
      ...new Map(
        restorers
          .flatMap(({ restorer }) => restorer.duplicateRowIds)
          .map((duplicate) => [
            `${duplicate.tabTitle}\n${duplicate.table}\n${duplicate.rowId}`,
            duplicate,
          ]),
      ).values(),
    ];
    if (duplicateRowIds.length > 0) {
      return { kind: "stopped", duplicateRowIds };
    }
    const restoredColumns: RestoredColumn[] = [];
    const homelessRows: HomelessRow[] = [];
    for (const { column, restorer } of restorers) {
      const restored = restorer.restore();
      homelessRows.push(...restored.homelessRows);
      requests.push(...restored.requests);
      const { tabTitle, header } = column;
      restoredColumns.push({ tabTitle, header, rowCount: restored.rowCount });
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
    };
  }
}

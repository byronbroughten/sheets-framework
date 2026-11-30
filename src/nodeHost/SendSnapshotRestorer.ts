import {
  HttpSpreadsheet,
  type HttpSpreadsheetProps,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import {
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

export interface SnapshotRestore {
  restoredColumns: RestoredColumn[];
  // Columns the send deleted and the restore recreated, with no column type, validation or format of their own.
  recreatedColumns: SnapshotColumn[];
  goneColumns: SnapshotColumn[];
  homelessRows: HomelessRow[];
}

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
  restore(): SnapshotRestore {
    const tabsNow = SnapshotCurrentTabs.read({
      spreadsheet: this.spreadsheet,
      snapshot: this.snapshot,
    });
    const { tabs, requests, columns: recreatedColumns } = tabsNow.recreated();
    const restoredColumns: RestoredColumn[] = [];
    const goneColumns: SnapshotColumn[] = [];
    const homelessRows: HomelessRow[] = [];
    for (const column of this.snapshot.columns) {
      const restorer = tabs.columnRestorer(column);
      if (restorer === undefined) {
        goneColumns.push(column);
        continue;
      }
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
    return { restoredColumns, recreatedColumns, goneColumns, homelessRows };
  }
}

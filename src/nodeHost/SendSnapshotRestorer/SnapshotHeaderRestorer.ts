import type { GoogleRequest } from "../../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type { SyncSharedRowId } from "../../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import type {
  SnapshotColumnTypeTrait,
  SnapshotHeaderTrait,
} from "../../01_SpreadsheetSchema/snapshotTraits.ts";
import { tableLayout } from "../../01_SpreadsheetSchema/tableLayout.ts";
import { columnCellsWrite } from "./columnCellsWrite.ts";
import type { CurrentTab } from "./SnapshotColumnRestorer.ts";

// The traits put back on the sheet's columns, a header here and a column type in SnapshotColumnTypeRestorer; a formula fill has SnapshotFormulaRestorer.
export type ColumnPropertyTrait = SnapshotHeaderTrait | SnapshotColumnTypeTrait;

export interface SnapshotHeaderRestorerProps {
  trait: SnapshotHeaderTrait;
  colIndex: number;
  tab: CurrentTab;
}

// A changed trait is left out of the requests, so a person's later edit is never overwritten.
export type TraitRestoreResult =
  | { kind: "restored"; requests: GoogleRequest[] }
  | { kind: "alreadyBack" }
  | { kind: "changed" }
  // Left out of the requests, as a format could land on the wrong row.
  | { kind: "sharedRowIds"; shared: SyncSharedRowId[] };

// A header a send changed, put back where its column stands now.
export class SnapshotHeaderRestorer {
  private trait: SnapshotHeaderTrait;
  private colIndex: number;
  private tab: CurrentTab;
  constructor(props: SnapshotHeaderRestorerProps) {
    this.trait = props.trait;
    this.colIndex = props.colIndex;
    this.tab = props.tab;
  }
  static init(props: SnapshotHeaderRestorerProps): SnapshotHeaderRestorer {
    return new SnapshotHeaderRestorer(props);
  }
  restore(): TraitRestoreResult {
    const { before, after, sheetGid } = this.trait;
    const rowIndex = headerRowIndexOf(this.trait);
    const now = String(this.tab.columns[this.colIndex]?.[rowIndex] ?? "");
    if (now === before) return { kind: "alreadyBack" };
    if (now !== after) return { kind: "changed" };
    const write = columnCellsWrite(
      { sheetGid, rowIndex, colIndex: this.colIndex },
      [before],
    );
    return { kind: "restored", requests: [write] };
  }
}

function headerRowIndexOf({ columnIdRowIndex }: SnapshotHeaderTrait): number {
  return columnIdRowIndex + tableLayout.headRowOffsets.columnId;
}

import type { GoogleRequest } from "../../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type { SyncSharedRowId } from "../../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import type { SnapshotHeadCellTrait } from "../../01_SpreadsheetSchema/snapshotTraits.ts";
import { tableLayout } from "../../01_SpreadsheetSchema/tableLayout.ts";
import { columnCellsWrite } from "./columnCellsWrite.ts";
import type { CurrentTab } from "./SnapshotColumnRestorer.ts";

export interface SnapshotHeadCellRestorerProps {
  trait: SnapshotHeadCellTrait;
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

// A header or group heading a send changed, put back in its head cell where its column stands now.
export class SnapshotHeadCellRestorer {
  static init(props: SnapshotHeadCellRestorerProps): SnapshotHeadCellRestorer {
    return new SnapshotHeadCellRestorer(props);
  }

  private trait: SnapshotHeadCellTrait;
  private colIndex: number;
  private tab: CurrentTab;

  constructor(props: SnapshotHeadCellRestorerProps) {
    this.trait = props.trait;
    this.colIndex = props.colIndex;
    this.tab = props.tab;
  }

  restore(): TraitRestoreResult {
    const { before, after, sheetGid } = this.trait;
    const rowIndex = headCellRowIndexOf(this.trait);
    const now = String(this.tab.columns[this.colIndex]?.[rowIndex] ?? "");
    if (now === String(before)) return { kind: "alreadyBack" };
    if (now !== after) return { kind: "changed" };
    const write = columnCellsWrite(
      { sheetGid, rowIndex, colIndex: this.colIndex },
      [before],
    );
    return { kind: "restored", requests: [write] };
  }
}

// Each trait is named for the head row it's written in.
function headCellRowIndexOf({
  trait,
  columnIdRowIndex,
}: SnapshotHeadCellTrait): number {
  const { headRowOffsets } = tableLayout;
  return columnIdRowIndex + headRowOffsets.columnId - headRowOffsets[trait];
}

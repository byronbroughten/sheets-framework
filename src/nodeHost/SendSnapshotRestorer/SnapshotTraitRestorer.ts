import type { SheetValue } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type { SnapshotTrait } from "../../01_SpreadsheetSchema/snapshotTraits.ts";
import { tableLayout } from "../../01_SpreadsheetSchema/tableLayout.ts";
import { enteredCell } from "./SnapshotColumnRestorer.ts";

type GoogleRequest = GoogleAppsScript.Sheets.Schema.Request;

export interface SnapshotTraitRestorerProps {
  trait: SnapshotTrait;
  colIndex: number;
  // The column's values from the tab's first row as it stands now.
  columnNow: SheetValue[];
}

// A changed trait is left out of the requests, so a person's later edit is never overwritten.
export type TraitRestoreResult =
  | { kind: "restored"; requests: GoogleRequest[] }
  | { kind: "alreadyBack" }
  | { kind: "changed" };

// One column trait a send changed, put back where its column stands now.
export class SnapshotTraitRestorer {
  private trait: SnapshotTrait;
  private colIndex: number;
  private columnNow: SheetValue[];
  constructor(props: SnapshotTraitRestorerProps) {
    this.trait = props.trait;
    this.colIndex = props.colIndex;
    this.columnNow = props.columnNow;
  }
  static init(props: SnapshotTraitRestorerProps): SnapshotTraitRestorer {
    return new SnapshotTraitRestorer(props);
  }
  restore(): TraitRestoreResult {
    const { before, after } = this.trait;
    const now = String(this.columnNow[this._headerRowIndex] ?? "");
    if (now === before) return { kind: "alreadyBack" };
    if (now !== after) return { kind: "changed" };
    return { kind: "restored", requests: [this._headerWrite()] };
  }
  private get _headerRowIndex(): number {
    return this.trait.columnIdRowIndex + tableLayout.headRowOffsets.columnId;
  }
  private _headerWrite(): GoogleRequest {
    return {
      updateCells: {
        range: {
          sheetId: this.trait.sheetGid,
          startRowIndex: this._headerRowIndex,
          endRowIndex: this._headerRowIndex + 1,
          startColumnIndex: this.colIndex,
          endColumnIndex: this.colIndex + 1,
        },
        rows: [{ values: [enteredCell(this.trait.before)] }],
        fields: "userEnteredValue",
      },
    };
  }
}

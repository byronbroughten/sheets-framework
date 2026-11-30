import type { SheetValue } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type { SnapshotHeaderTrait } from "../../01_SpreadsheetSchema/snapshotTraits.ts";
import { tableLayout } from "../../01_SpreadsheetSchema/tableLayout.ts";
import { columnCellsWrite } from "./columnCellsWrite.ts";

type GoogleRequest = GoogleAppsScript.Sheets.Schema.Request;

export interface SnapshotTraitRestorerProps {
  trait: SnapshotHeaderTrait;
  colIndex: number;
  // The column's values from the tab's first row as it stands now.
  columnNow: SheetValue[];
}

// A changed trait is left out of the requests, so a person's later edit is never overwritten.
export type TraitRestoreResult =
  | { kind: "restored"; requests: GoogleRequest[] }
  | { kind: "alreadyBack" }
  | { kind: "changed" };

// A header a send changed, put back where its column stands now; a formula fill has SnapshotFormulaRestorer.
export class SnapshotTraitRestorer {
  private trait: SnapshotHeaderTrait;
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
    const { sheetGid, before } = this.trait;
    return columnCellsWrite(
      { sheetGid, rowIndex: this._headerRowIndex, colIndex: this.colIndex },
      [before],
    );
  }
}

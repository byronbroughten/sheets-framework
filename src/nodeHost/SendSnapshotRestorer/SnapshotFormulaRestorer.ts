import type { GoogleRequest } from "../../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type { SheetValue } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type { SnapshotFormulaTrait } from "../../01_SpreadsheetSchema/snapshotTraits.ts";
import { topDataRowIndexOf } from "../../01_SpreadsheetSchema/topDataRowIndexOf.ts";
import { columnCellsWrite } from "./columnCellsWrite.ts";

export interface SnapshotFormulaRestorerProps {
  trait: SnapshotFormulaTrait;
  colIndex: number;
  // The column's and its Table's ID column's values from the tab's first row as they stand now; no IDs where the ID column is gone.
  columnNow: SheetValue[];
  rowIdsNow: SheetValue[];
  // One past the Table's last body row now, so a row added since is reached.
  bodyEndRowIndex: number;
  // The row IDs a saved column of the same Table and column ID puts back, which this leaves to it.
  savedRowIds: Set<string>;
}

// A recorded row holding neither the send's formula nor its own earlier one is named, never overwritten.
export interface FormulaRestoreResult {
  requests: GoogleRequest[];
  changedRowIds: string[];
}

// A send's formula fill undone row by row: each recorded row gets its own earlier cell, and a row added since gets the earlier top formula.
export class SnapshotFormulaRestorer {
  static init(props: SnapshotFormulaRestorerProps): SnapshotFormulaRestorer {
    return new SnapshotFormulaRestorer(props);
  }

  private trait: SnapshotFormulaTrait;
  private colIndex: number;
  private columnNow: SheetValue[];
  private rowIdsNow: SheetValue[];
  private bodyEndRowIndex: number;
  private savedRowIds: Set<string>;

  constructor(props: SnapshotFormulaRestorerProps) {
    this.trait = props.trait;
    this.colIndex = props.colIndex;
    this.columnNow = props.columnNow;
    this.rowIdsNow = props.rowIdsNow;
    this.bodyEndRowIndex = props.bodyEndRowIndex;
    this.savedRowIds = props.savedRowIds;
  }

  restore(): FormulaRestoreResult {
    const requests: GoogleRequest[] = [];
    const changedRowIds: string[] = [];
    const { sheetGid, columnIdRowIndex, before, after } = this.trait;
    for (
      let rowIndex = topDataRowIndexOf(columnIdRowIndex);
      rowIndex < this.bodyEndRowIndex;
      rowIndex++
    ) {
      const rowId = String(this.rowIdsNow[rowIndex] ?? "");
      if (this.savedRowIds.has(rowId)) continue;
      const recorded = this._recorded(rowId);
      const target = recorded ?? before;
      const now = String(this.columnNow[rowIndex] ?? "");
      if (now === String(target)) continue;
      if (now === after) {
        const cell = { sheetGid, rowIndex, colIndex: this.colIndex };
        requests.push(columnCellsWrite(cell, [target]));
      } else if (recorded !== undefined) {
        changedRowIds.push(rowId);
      }
    }
    return { requests, changedRowIds };
  }

  // Undefined for a row without an ID, or one added since the send.
  private _recorded(rowId: string): SheetValue | undefined {
    const { formulasByRowId } = this.trait;
    if (!Object.hasOwn(formulasByRowId, rowId)) return undefined;
    return formulasByRowId[rowId];
  }
}

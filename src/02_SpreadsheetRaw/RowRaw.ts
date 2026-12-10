// First, out of order: entering the RowCommonRaw <-> TableRaw cycle here loads HeadRowBaseRaw before its base class, in the bundle.
import "./TableRaw.ts";

import type {
  CellValue,
  CellValueName,
} from "../00_Source/CellValues/cellValues.ts";
import type { RowRawProps } from "./ClassBases/RowBaseRaw.ts";
import { RowCommonRaw } from "./ClassBases/RowCommonRaw.ts";

export class RowRaw extends RowCommonRaw {
  constructor(props: RowRawProps) {
    super(props);
    this.validateIsDataRow();
  }

  get workingValueArr(): CellValue[] {
    return [...this.rowState.values()].map((cellState) => cellState.value);
  }

  /** Throws on a row never fetched, so a decision branching on this cell queues its fetch in the same cycle, or says at the call site what an unfetched row means. */
  valueOrEmpty<VN extends CellValueName = CellValueName>(
    colIndex: number,
  ): CellValue<VN> | "" {
    return this.cell<VN>(colIndex).valueOrEmpty();
  }
  delete(): void {
    this.table.assertRowIndexesNotStale();
    this.validateTableKeepsADataRow();
    this.remove();
    this.queueRowWrite({ action: "deleteRow" });
    // this.endRowIndex--;
  }
  append(): this {
    if (this.rowInWorking()) {
      throw new Error(
        `Cannot append ${this.rowLabel(this.rowIndex)} because it is already in the working view.`,
      );
    }
    this.rowStates.set(this.rowIndex, new Map());
    this.queueRowWrite({ action: "appendRow" });
    this.table.growDataRowCount();
    return this;
  }

  private validateIsDataRow(): void {
    if (!this.isDataRow) {
      throw new Error(
        `Cannot perform this operation: ${this.rowLabel(this.rowIndex)} is not a data row.`,
      );
    }
  }
  // Growth pastes a new row's formulas from the body row above it (the model row), so one must survive.
  private validateTableKeepsADataRow(): void {
    if (!this.table.isDownToLastDataRow) return;
    throw new Error(
      `Cannot delete ${this.rowLabel(this.rowIndex)} of ${this.table.tableLabel}: it is the Table's last data row, and a Table may never be left with none. Clear the row instead.`,
    );
  }
}

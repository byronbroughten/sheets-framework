import { Obj } from "@byronbroughten/utils/obj";

import type {
  CellValue,
  CellValueName,
} from "../../00_Source/CellValues/cellValues.ts";
import { CellRaw } from "../CellRaw.ts";
import { emptyStateRaw } from "../ClassTypes/emptyStateRaw.ts";
import type {
  RowWriteFillCellProps,
  RowWriteProps,
  RowWrites,
} from "../ClassTypes/StateRaw.ts";
import { TableRaw } from "../TableRaw.ts";
import { RowBaseRaw } from "./RowBaseRaw.ts";

export abstract class RowCommonRaw extends RowBaseRaw {
  get table(): TableRaw {
    return new TableRaw(this.tableRawProps);
  }
  abstract get workingValueArr(): CellValue[];
  get isQueuedForDelete(): boolean {
    return (
      this.tableState.writeQueue.rows.get(this.rowIndex)?.shouldDeleteRow ===
      true
    );
  }
  get writes(): RowWrites {
    this._ensureWritesExist();
    return this.tableState.writeQueue.rows.get(this.rowIndex) as RowWrites;
  }

  // A data row past the table's last row doesn't exist yet — append it instead.
  validateIsWritable(): void {
    super.validateIsWritable();
    if (!this.isDataRow || this.rowInWorking()) return;
    if (this.rowIndex >= this.table.dataRowCount) {
      throw new Error(
        `Cannot write to ${this.rowLabel(this.rowIndex)} because it is past the last row of sheetGid ${this.sheetGid}'s table. Append the row first.`,
      );
    }
  }
  // A queued delete and a selector's prune outlive a same-run re-fetch; recreating the row would undo them.
  ensureStateExists(): void {
    if (this.isQueuedForDelete) return;
    if (this.table.isOutsideSelection(this.rowIndex)) return;
    super.ensureStateExists();
  }
  ensureFullWorkingDataCells(): void {
    this.ensureStateExists();
    for (const colIndex of this.table.fullTableColIndexes) {
      this.cell(colIndex).ensureInWorking();
    }
  }
  cell<VN extends CellValueName = CellValueName>(
    colIndex: number,
  ): CellRaw<VN> {
    return new CellRaw<VN>({
      ...this.tableRawProps,
      rowIndex: this.rowIndex,
      colIndex,
    });
  }
  hasValue(value: unknown): boolean {
    return this.workingValueArr.includes(value as CellValue);
  }
  remove(): void {
    this.rowStates.delete(this.rowIndex);
  }

  // eslint-disable-next-line style/parameter-shape -- the pair is assignable one way only, yet `CellValue` includes number, so a call could pass a value and a column index in the wrong order and compile.
  updateValue({
    colIndex,
    value,
  }: {
    colIndex: number;
    value: CellValue;
  }): this {
    this.cell(colIndex).updateValue(value);
    return this;
  }
  gatherFetchFull(): this {
    this.table.assertTableIsKnown();
    this.table.gatherFetchRange(this.table.fullRowFetchRange(this.rowIndex));
    this.tableState.fetchQueue.toFinalize.rows.add(this.rowIndex);
    return this;
  }
  queueRowWrite(props: RowWriteProps): this {
    const writes = this.writes;
    if (writes.shouldDeleteRow) return this;
    const actions = {
      appendRow: (_: RowWriteProps) => (writes.shouldAppendRow = true),
      deleteRow: (_: RowWriteProps) => (writes.shouldDeleteRow = true),
      fillCell: (props: RowWriteProps) => {
        const { colIndex, ...rest } = props as RowWriteFillCellProps;
        const incoming = Obj.strictOmit(rest, "action");
        const merged = {
          ...writes.fillCells.get(colIndex),
          ...incoming,
        };
        if ("formula" in incoming) delete merged.value;
        if ("value" in incoming) delete merged.formula;
        writes.fillCells.set(colIndex, merged);
      },
    };
    actions[props.action](props);
    return this;
  }
  gatherDeleteTableRowsOperation(): void {
    this.writeOperations.deleteTableRows.push({
      kind: "deleteTableRows",
      range: this.table.dataRowGridRange(this.rowIndex),
    });
  }

  private _ensureWritesExist(): void {
    const rowWrites = this.tableState.writeQueue.rows;
    if (!rowWrites.has(this.rowIndex)) {
      rowWrites.set(this.rowIndex, emptyStateRaw.rowWrites());
    }
  }
}

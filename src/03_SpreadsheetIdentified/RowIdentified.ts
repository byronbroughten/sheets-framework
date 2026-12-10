import type {
  CellValue,
  NotEmpty,
} from "../00_Source/CellValues/cellValues.ts";
import { type Value } from "../01_SpreadsheetSchema/configReaders/valueSchemas.ts";
import { RowRaw } from "../02_SpreadsheetRaw/RowRaw.ts";
import { CellIdentified } from "./CellIdentified.ts";
import type { RowIdentifiedProps } from "./ClassBases/RowBaseIdentified.ts";
import { RowCommonIdentified } from "./ClassBases/RowCommonIdentified.ts";
import { TableIdentified } from "./TableIdentified.ts";

export class RowIdentified extends RowCommonIdentified {
  constructor(props: RowIdentifiedProps) {
    super(props);
    void this.raw;
  }

  get table(): TableIdentified {
    return new TableIdentified(this.tableIdentifiedProps);
  }
  get raw(): RowRaw {
    return new RowRaw(this.rowIdentifiedProps);
  }
  get workingValueArr(): CellValue[] {
    return this.raw.workingValueArr;
  }
  get workingColumnIds(): string[] {
    return [...this.raw.rowState.keys()].map((colIndex) =>
      this.table.columnResolver.columnIdAt(colIndex),
    );
  }
  get isInWorking(): boolean {
    return this.raw.rowInWorking();
  }
  get isQueuedForDelete(): boolean {
    return this.raw.isQueuedForDelete;
  }
  // Raw decides, since a checkbox column's blank reads as false and an unread row isn't empty.
  get isBlank(): boolean {
    if (!this.isInWorking) return false;
    return this._workingBlankTestCells.every((cell) => cell.raw.isEmpty);
  }
  get isReusable(): boolean {
    return this.isBlank && !this.raw.isReserved;
  }

  valueOrEmpty(columnId: string): Value {
    return this.cell(columnId).valueOrEmpty();
  }
  valueNotEmpty(columnId: string): NotEmpty<Value> {
    return this.cell(columnId).valueNotEmpty();
  }
  updateValue(columnId: string, value: Value): this {
    this.cell(columnId).updateValue(value);
    return this;
  }
  cell(columnId: string): CellIdentified {
    return new CellIdentified({
      ...this.rowIdentifiedProps,
      columnId,
    });
  }
  updateToDefault(...columnIds: string[]): RowIdentified {
    for (const columnId of columnIds) this.cell(columnId).updateToDefault();
    return this;
  }
  reserve(): void {
    this.raw.reserve();
  }
  // A blank row needs no writes, but its reservation must lift either way.
  clearValues(): this {
    if (!this.isBlank) {
      for (const columnId of this.table.nonFormulaColumnIds) {
        this.updateValue(columnId, "");
      }
    }
    this.raw.release();
    return this;
  }
  delete(): void {
    if (this.table.raw.isDownToLastDataRow) {
      this.clearValues();
    } else {
      this.raw.delete();
    }
  }

  private get _workingBlankTestCells(): CellIdentified[] {
    return this.table.blankTestColumnIds
      .map((columnId) => this.cell(columnId))
      .filter((cell) => cell.isInWorking);
  }
}

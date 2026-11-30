import type { TabTable } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type {
  ColumnTypeBaseline,
  ColumnValidationRule,
} from "../../01_SpreadsheetSchema/columnBaseline.ts";
import type {
  SnapshotColumnTypeTrait,
  SnapshotHeaderTrait,
} from "../../01_SpreadsheetSchema/snapshotTraits.ts";
import { tableLayout } from "../../01_SpreadsheetSchema/tableLayout.ts";
import { columnCellsWrite } from "./columnCellsWrite.ts";
import type { CurrentTab } from "./SnapshotColumnRestorer.ts";

type GoogleRequest = GoogleAppsScript.Sheets.Schema.Request;

// The traits this puts back on the sheet's columns; a formula fill has SnapshotFormulaRestorer.
export type ColumnPropertyTrait = SnapshotHeaderTrait | SnapshotColumnTypeTrait;

export interface SnapshotTraitRestorerProps {
  trait: ColumnPropertyTrait;
  colIndex: number;
  tab: CurrentTab;
  table: TabTable;
}

// A changed trait is left out of the requests, so a person's later edit is never overwritten. A column type's request is one per Table, built once every trait is judged.
export type TraitRestoreResult =
  | { kind: "restored"; requests: GoogleRequest[] }
  | { kind: "alreadyBack" }
  | { kind: "changed" };

// A header, or a column type and rule, a send changed, put back where its column stands now.
export class SnapshotTraitRestorer {
  private trait: ColumnPropertyTrait;
  private colIndex: number;
  private tab: CurrentTab;
  private table: TabTable;
  constructor(props: SnapshotTraitRestorerProps) {
    this.trait = props.trait;
    this.colIndex = props.colIndex;
    this.tab = props.tab;
    this.table = props.table;
  }
  static init(props: SnapshotTraitRestorerProps): SnapshotTraitRestorer {
    return new SnapshotTraitRestorer(props);
  }
  restore(): TraitRestoreResult {
    const { trait } = this;
    if (trait.trait === "header") return this._headerRestore(trait);
    return this._columnTypeRestore(trait);
  }
  private _headerRestore(trait: SnapshotHeaderTrait): TraitRestoreResult {
    const { before, after } = trait;
    const rowIndex = headerRowIndexOf(trait);
    const now = String(this.tab.columns[this.colIndex]?.[rowIndex] ?? "");
    if (now === before) return { kind: "alreadyBack" };
    if (now !== after) return { kind: "changed" };
    const { sheetGid } = trait;
    const write = columnCellsWrite(
      { sheetGid, rowIndex, colIndex: this.colIndex },
      [before],
    );
    return { kind: "restored", requests: [write] };
  }
  private _columnTypeRestore({
    before,
    after,
  }: SnapshotColumnTypeTrait): TraitRestoreResult {
    const now = liveColumnType(
      this.table,
      this.colIndex - this.table.range.startColumnIndex,
    );
    if (isSameColumnType(now, before)) return { kind: "alreadyBack" };
    if (!isSameColumnType(now, after)) return { kind: "changed" };
    return { kind: "restored", requests: [] };
  }
}

function headerRowIndexOf({ columnIdRowIndex }: SnapshotHeaderTrait): number {
  return columnIdRowIndex + tableLayout.headRowOffsets.columnId;
}

// A column Google lists no type or rule for is on Automatic with no rule, as the forward send leaves a null out.
export function liveColumnType(
  table: TabTable,
  columnIndex: number,
): ColumnTypeBaseline {
  const column = table.columnProperties.find(
    (properties) => properties.columnIndex === columnIndex,
  );
  return { type: column?.columnType ?? null, rule: column?.rule ?? null };
}

function isSameColumnType(
  one: ColumnTypeBaseline,
  other: ColumnTypeBaseline,
): boolean {
  return one.type === other.type && isSameRule(one.rule, other.rule);
}

function isSameRule(
  one: ColumnValidationRule | null,
  other: ColumnValidationRule | null,
): boolean {
  if (one === null || other === null) return one === other;
  return (
    one.condition === other.condition &&
    one.values.length === other.values.length &&
    one.values.every((value, index) => value === other.values[index])
  );
}

import type { TabTable } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type {
  ColumnTypeBaseline,
  ColumnValidationRule,
} from "../../01_SpreadsheetSchema/columnBaseline.ts";
import type { SnapshotColumnTypeTrait } from "../../01_SpreadsheetSchema/snapshotTraits.ts";
import { liveColumnType } from "./liveTableColumns.ts";
import type { TraitRestoreResult } from "./SnapshotTraitRestorer.ts";

export interface SnapshotColumnTypeRestorerProps {
  trait: SnapshotColumnTypeTrait;
  colIndex: number;
  table: TabTable;
}

// A column type and rule a send changed, judged where its column stands now; its request is one per Table, built once every trait is judged.
export class SnapshotColumnTypeRestorer {
  private trait: SnapshotColumnTypeTrait;
  private colIndex: number;
  private table: TabTable;
  constructor(props: SnapshotColumnTypeRestorerProps) {
    this.trait = props.trait;
    this.colIndex = props.colIndex;
    this.table = props.table;
  }
  static init(
    props: SnapshotColumnTypeRestorerProps,
  ): SnapshotColumnTypeRestorer {
    return new SnapshotColumnTypeRestorer(props);
  }
  restore(): TraitRestoreResult {
    const { before, after } = this.trait;
    const now = liveColumnType(this.table, this.colIndex);
    if (isSameColumnType(now, before)) return { kind: "alreadyBack" };
    if (!isSameColumnType(now, after)) return { kind: "changed" };
    return { kind: "restored", requests: [] };
  }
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

import type { TabTable } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type {
  ColumnTypeBaseline,
  ColumnValidationRule,
} from "../../01_SpreadsheetSchema/columnBaseline.ts";
import type {
  SnapshotColumnTypeTrait,
  SnapshotNumberFormat,
} from "../../01_SpreadsheetSchema/snapshotTraits.ts";
import type { ColumnFormatRow } from "../columnFormatRows.ts";
import { columnNumberFormatWrite } from "./columnNumberFormatWrite.ts";
import { liveColumnType } from "./liveTableColumns.ts";
import type { TraitRestoreResult } from "./SnapshotTraitRestorer.ts";

type GoogleRequest = GoogleAppsScript.Sheets.Schema.Request;

export interface SnapshotColumnTypeRestorerProps {
  trait: SnapshotColumnTypeTrait;
  colIndex: number;
  table: TabTable;
  // As they stood before any column was recreated.
  formatRowsNow: ColumnFormatRow[];
}

interface FormatRestore {
  requests: GoogleRequest[];
  hasChanged: boolean;
}

// A column type and rule a send changed, judged with its cells' number formats where its column stands now; the type's request is one per Table, built once every trait is judged, so the requests here are the formats' alone.
export class SnapshotColumnTypeRestorer {
  private trait: SnapshotColumnTypeTrait;
  private colIndex: number;
  private table: TabTable;
  private formatRowsNow: ColumnFormatRow[];
  constructor(props: SnapshotColumnTypeRestorerProps) {
    this.trait = props.trait;
    this.colIndex = props.colIndex;
    this.table = props.table;
    this.formatRowsNow = props.formatRowsNow;
  }
  static init(
    props: SnapshotColumnTypeRestorerProps,
  ): SnapshotColumnTypeRestorer {
    return new SnapshotColumnTypeRestorer(props);
  }
  restore(): TraitRestoreResult {
    const { before, after } = this.trait;
    const now = liveColumnType(this.table, this.colIndex);
    const isTypeBack = isSameColumnType(now, before);
    if (!isTypeBack && !isSameColumnType(now, after)) {
      return { kind: "changed" };
    }
    const { requests, hasChanged } = this._formatRestore();
    if (hasChanged) return { kind: "changed" };
    if (isTypeBack && requests.length === 0) return { kind: "alreadyBack" };
    return { kind: "restored", requests };
  }
  // A row the snapshot holds no earlier format for, such as one added since the send, is left as it is.
  private _formatRestore(): FormatRestore {
    const { numberFormats, sheetGid } = this.trait;
    const requests: GoogleRequest[] = [];
    let hasChanged = false;
    for (const { rowId, rowIndex, numberFormat } of this.formatRowsNow) {
      const before = numberFormats?.before[rowId];
      if (before === undefined) continue;
      if (isSameNumberFormat(numberFormat, before)) continue;
      const after = numberFormats?.after?.[rowId];
      if (after !== undefined && !isSameNumberFormat(numberFormat, after)) {
        hasChanged = true;
        continue;
      }
      const cell = { sheetGid, rowIndex, colIndex: this.colIndex };
      requests.push(columnNumberFormatWrite(cell, before));
    }
    return { requests, hasChanged };
  }
}

function isSameColumnType(
  one: ColumnTypeBaseline,
  other: ColumnTypeBaseline,
): boolean {
  return one.type === other.type && isSameRule(one.rule, other.rule);
}

function isSameNumberFormat(
  one: SnapshotNumberFormat | null,
  other: SnapshotNumberFormat | null,
): boolean {
  return one?.type === other?.type && one?.pattern === other?.pattern;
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

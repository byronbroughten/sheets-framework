import type { GoogleRequest } from "../../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type { TabTable } from "../../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import type { EnteredNumberFormat } from "../../00_Source/RawSource/RawSource.ts";
import type {
  ColumnTypeBaseline,
  ColumnValidationRule,
} from "../../01_SpreadsheetSchema/columnBaseline.ts";
import type { SyncSharedRowId } from "../../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import type { SnapshotColumnTypeTrait } from "../../01_SpreadsheetSchema/snapshotTraits.ts";
import type { ColumnFormatRow } from "../ColumnFormatTabs.ts";
import { columnNumberFormatWrite } from "./columnNumberFormatWrite.ts";
import { liveColumnType } from "./liveTableColumns.ts";
import type { TraitRestoreResult } from "./SnapshotHeadCellRestorer.ts";

export interface SnapshotColumnTypeRestorerProps {
  trait: SnapshotColumnTypeTrait;
  colIndex: number;
  table: TabTable;
  // As they stood before any column was recreated.
  formatRowsNow: ColumnFormatRow[];
}

interface FormatRestore {
  requests: GoogleRequest[];
  // Only the IDs whose rows hold a format to put back.
  sharedRowIds: SyncSharedRowId[];
  hasChanged: boolean;
}

// A column type and rule a send changed, judged with its cells' number formats where its column stands now; the type's request is one per Table, built once every trait is judged, so the requests here are the formats' alone.
export class SnapshotColumnTypeRestorer {
  static init(
    props: SnapshotColumnTypeRestorerProps,
  ): SnapshotColumnTypeRestorer {
    return new SnapshotColumnTypeRestorer(props);
  }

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

  restore(): TraitRestoreResult {
    const { before, after } = this.trait;
    const now = liveColumnType(this.table, this.colIndex);
    const isTypeBack = columnTypesEqual(now, before);
    if (!isTypeBack && !columnTypesEqual(now, after)) {
      return { kind: "changed" };
    }
    const { requests, sharedRowIds, hasChanged } = this._formatRestore();
    if (hasChanged) return { kind: "changed" };
    if (sharedRowIds.length > 0) {
      return { kind: "sharedRowIds", shared: sharedRowIds };
    }
    if (isTypeBack && requests.length === 0) return { kind: "alreadyBack" };
    return { kind: "restored", requests };
  }

  // A row the snapshot holds no earlier format for, such as one added since the send, is left as it is.
  private _formatRestore(): FormatRestore {
    const { numberFormats, sheetGid } = this.trait;
    const requests: GoogleRequest[] = [];
    const sharedRowIds: SyncSharedRowId[] = [];
    let hasChanged = false;
    for (const [rowId, rows] of rowsById(this.formatRowsNow)) {
      const before = numberFormats?.before[rowId];
      if (before === undefined) continue;
      const after = numberFormats?.after?.[rowId];
      const [differing] = rows.filter(
        ({ numberFormat }) => !numberFormatsEqual(numberFormat, before),
      );
      if (differing === undefined) continue;
      const { rowIndex, numberFormat } = differing;
      if (rows.length > 1) {
        const sheetRows = rows.map((row) => row.rowIndex + 1);
        sharedRowIds.push({ rowId, sheetRows });
      } else if (
        after !== undefined &&
        !numberFormatsEqual(numberFormat, after)
      ) {
        hasChanged = true;
      } else {
        const cell = { sheetGid, rowIndex, colIndex: this.colIndex };
        requests.push(columnNumberFormatWrite(cell, before));
      }
    }
    return { requests, sharedRowIds, hasChanged };
  }
}

// Every row of an ID rows share.
function rowsById(rows: ColumnFormatRow[]): Map<string, ColumnFormatRow[]> {
  return rows.reduce(
    (byId, row) => byId.set(row.rowId, [...(byId.get(row.rowId) ?? []), row]),
    new Map<string, ColumnFormatRow[]>(),
  );
}

function columnTypesEqual(
  one: ColumnTypeBaseline,
  other: ColumnTypeBaseline,
): boolean {
  return one.type === other.type && rulesEqual(one.rule, other.rule);
}

function numberFormatsEqual(
  one: EnteredNumberFormat | null,
  other: EnteredNumberFormat | null,
): boolean {
  return one?.type === other?.type && one?.pattern === other?.pattern;
}

function rulesEqual(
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

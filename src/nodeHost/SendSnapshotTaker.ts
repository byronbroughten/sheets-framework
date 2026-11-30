import {
  HttpSpreadsheet,
  type HttpSpreadsheetProps,
  type SheetValue,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI/HttpSpreadsheet.ts";
import { tableLayout } from "../01_SpreadsheetSchema/tableLayout.ts";
import type {
  HeldColumn,
  HeldItem,
} from "./FlushClassifier/flushClassifierTypes.ts";
import {
  columnKey,
  type FlushSnapshotPlan,
  type KeyableColumn,
  type PlannedColumn,
} from "./flushSnapshotPlan.ts";
import {
  SnapshotTabFingerprints,
  wholeColumnRange,
} from "./SendSnapshotTaker/SnapshotTabFingerprints.ts";

// A body cell whose row's ID cell was blank or unread before the send, named by its sheet row, base 1.
export interface UnkeyedSnapshotCell {
  sheetRow: number;
  value: SheetValue;
}

// A held column as it stood before the send, head rows included, so a deleted column can be recreated where it was.
export interface SnapshotColumn extends Pick<
  HeldColumn,
  | "sheetGid"
  | "tabTitle"
  | "table"
  | "tableId"
  | "header"
  | "colIndex"
  | "columnIdRowIndex"
> {
  columnId: string;
  // The column ID its Table's ID column held before the send, which finds that column after a header rename; undefined where it was blank or unread.
  idColumnId?: string | undefined;
  // From the column ID row to the header row, by position: head rows have no row ID.
  headValues: SheetValue[];
  // Each body cell by the ID its row held before the send, a blank included, so restore clears a cell the send filled.
  cellsByRowId: Record<string, SheetValue>;
  // Only the non-blank ones, which restore names as homeless.
  cellsWithoutRowId: UnkeyedSnapshotCell[];
}

// A held column as the before-read gave it, from the tab's first row; Google trims the column's trailing blanks.
interface CapturedColumn {
  column: KeyableColumn;
  columnId: string;
  values: SheetValue[];
}

// Each row of an affected tab, read from columns the send doesn't change, before the send.
export interface TabFingerprintsBefore extends Pick<
  HeldColumn,
  "sheetGid" | "tabTitle"
> {
  colIndexes: number[];
  before: SheetValue[][];
}

// The same columns read again after the send.
interface TabFingerprintsAfter extends TabFingerprintsBefore {
  after: SheetValue[][];
}

// A tab the send deleted, so it has no rows after it.
interface TabGoneAfterSend extends TabFingerprintsBefore {
  isGoneAfterSend: true;
}

export type TabFingerprints = TabFingerprintsAfter | TabGoneAfterSend;

// What a send changes, as it stood just before the send, and the held items only version history undoes.
export interface SendSnapshot {
  columns: SnapshotColumn[];
  fingerprints: TabFingerprints[];
  versionHistoryItems: HeldItem[];
}

export type SendSnapshotTakerProps = HttpSpreadsheetProps;

// One snapshot per send: each column is read before the first flush that changes it.
export class SendSnapshotTaker {
  private spreadsheet: HttpSpreadsheet;
  private columns: CapturedColumn[];
  private capturedColumnKeys: Set<string>;
  private tabFingerprints: SnapshotTabFingerprints;
  private versionHistoryItems: HeldItem[];
  private hasStarted: boolean;
  constructor(props: SendSnapshotTakerProps) {
    this.spreadsheet = HttpSpreadsheet.init(props);
    this.columns = [];
    this.capturedColumnKeys = new Set();
    this.tabFingerprints = SnapshotTabFingerprints.init();
    this.versionHistoryItems = [];
    this.hasStarted = false;
  }
  static init(props: SendSnapshotTakerProps): SendSnapshotTaker {
    return new SendSnapshotTaker(props);
  }
  // Called just before a covered flush goes out; a plan holding nothing takes no read.
  capture({ columns, versionHistoryItems }: FlushSnapshotPlan): this {
    if (columns.length === 0 && versionHistoryItems.length === 0) return this;
    this.hasStarted = true;
    this.versionHistoryItems.push(...versionHistoryItems);
    const freshColumns = columns.filter(
      ({ column }) => !this.capturedColumnKeys.has(columnKey(column)),
    );
    const freshRanges = freshColumns.map(({ column }) =>
      wholeColumnRange(column.tabTitle, column.colIndex),
    );
    const freshValues = this.tabFingerprints.readNew(
      columns,
      freshRanges,
      (ranges) => this._columnValues(ranges),
    );
    for (const [index, planned] of freshColumns.entries()) {
      this._keepColumn(planned, freshValues[index] ?? []);
    }
    return this;
  }
  // Reads the fingerprint columns again after the send's last flush, each tab under its title then; undefined when the send held nothing.
  finished(): SendSnapshot | undefined {
    if (!this.hasStarted) return undefined;
    const titlesNow = this._tabTitlesNow();
    const fingerprints = this.tabFingerprints.after(titlesNow, (ranges) =>
      this._columnValues(ranges),
    );
    return {
      columns: this.columns.map((captured) =>
        keyedColumn(captured, this._idColumnBefore(captured, fingerprints)),
      ),
      fingerprints,
      versionHistoryItems: this.versionHistoryItems,
    };
  }
  // A held ID column's before-read, else its fingerprint column's, where it is one.
  private _idColumnBefore(
    { column }: CapturedColumn,
    fingerprints: TabFingerprints[],
  ): SheetValue[] {
    const { sheetGid, idColIndex } = column;
    const held = this.columns.find(
      (each) =>
        each.column.sheetGid === sheetGid &&
        each.column.colIndex === idColIndex,
    );
    if (held !== undefined) return held.values;
    const tab = fingerprints.find((each) => each.sheetGid === sheetGid);
    const index = tab?.colIndexes.indexOf(idColIndex) ?? -1;
    // Unread: changed but not held, or of a Table other than the one the tab's fingerprint columns were chosen for.
    if (tab === undefined || index === -1) return [];
    return tab.before.map((row) => row[index] ?? "");
  }
  // By sheet ID, since the send may have renamed or deleted a tab; a send that changed no tab's columns takes no read.
  private _tabTitlesNow(): Map<number, string> {
    if (!this.tabFingerprints.hasTabs) return new Map();
    return new Map(
      this.spreadsheet
        .tabGrids()
        .map(({ sheetGid, title }) => [sheetGid, title]),
    );
  }
  private _keepColumn(
    { column, items }: PlannedColumn,
    values: SheetValue[],
  ): void {
    const columnId = columnIdOf(values[column.columnIdRowIndex]);
    // RunReads.heldColumn drops a column whose ID read blank, so this guards an ID cleared after the dry run, or one the run never read.
    if (columnId === undefined) {
      this.versionHistoryItems.push(...items);
      return;
    }
    this.capturedColumnKeys.add(columnKey(column));
    this.columns.push({ column, columnId, values });
  }
  private _columnValues(ranges: string[]): SheetValue[][] {
    if (ranges.length === 0) return [];
    return this.spreadsheet.columnValues(ranges);
  }
}

function columnIdOf(value: SheetValue | undefined): string | undefined {
  return typeof value === "string" && value !== "" ? value : undefined;
}

// The column's head rows by position and each body row's cell by the row ID it held before the send.
function keyedColumn(
  { column, columnId, values }: CapturedColumn,
  idsBefore: SheetValue[],
): SnapshotColumn {
  const { sheetGid, tabTitle, table, tableId, header, colIndex } = column;
  const { columnIdRowIndex } = column;
  const topDataRowIndex = topDataRowIndexOf(columnIdRowIndex);
  const cellsByRowId: Record<string, SheetValue> = {};
  const cellsWithoutRowId: UnkeyedSnapshotCell[] = [];
  const rowCount = Math.max(values.length, idsBefore.length);
  for (let rowIndex = topDataRowIndex; rowIndex < rowCount; rowIndex++) {
    const value = values[rowIndex] ?? "";
    const rowId = idsBefore[rowIndex] ?? "";
    if (rowId !== "") {
      cellsByRowId[String(rowId)] = value;
    } else if (value !== "") {
      cellsWithoutRowId.push({ sheetRow: rowIndex + 1, value });
    }
  }
  return {
    sheetGid,
    tabTitle,
    table,
    tableId,
    header,
    colIndex,
    columnIdRowIndex,
    columnId,
    idColumnId: columnIdOf(idsBefore[columnIdRowIndex]),
    headValues: Array.from(
      { length: tableLayout.headerZoneDepth },
      (_, index) => values[columnIdRowIndex + index] ?? "",
    ),
    cellsByRowId,
    cellsWithoutRowId,
  };
}

// Save and restore both start a column's body cells here.
export function topDataRowIndexOf(columnIdRowIndex: number): number {
  return columnIdRowIndex + tableLayout.headerZoneDepth;
}

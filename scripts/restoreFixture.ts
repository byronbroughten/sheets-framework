// The scripts project installs no configs, and valueTypesTableSheet reads them as it loads; each test imports them first too.
import "../dev/installDevConfigs.ts";

import { expect } from "vitest";

import type { GoogleRequest } from "../src/00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import { tableLayout } from "../src/01_SpreadsheetSchema/tableLayout.ts";
import type { GridCell } from "../src/nodeHost/FlushClassifier/flushClassifierTypes.ts";
import { fakeSheetsHttpTransport } from "../src/testSupport/fakeSheetsHttpTransport.ts";
import {
  type FakeSheetsService,
  stubSheetsService,
} from "../src/testSupport/fakeSheetsService.ts";
import { heldMarks } from "../src/testSupport/heldMarks.ts";
import {
  type ValueTypesBodyRow,
  type ValueTypesColumnName,
  valueTypesColumnNames,
  valueTypesGid,
  valueTypesTableSheet,
} from "../src/testSupport/valueTypesTableSheet.ts";
import {
  choreSheetsConfig,
  srcModule,
  type UndoableSend,
  undoableSendOver,
} from "./choreFixture.ts";

export const topDataRowIndex = tableLayout.headerZoneDepth;

// The Value Types Table's columns, with its ID column or without.
export interface TableCase {
  columnNames: ValueTypesColumnName[];
}

export const withRowIds: TableCase = { columnNames: valueTypesColumnNames() };
export const withoutRowIds: TableCase = {
  columnNames: valueTypesColumnNames().filter((name) => name !== "id"),
};

export function colOf(
  { columnNames }: TableCase,
  name: ValueTypesColumnName,
): number {
  return columnNames.indexOf(name);
}

// One column's values on the Table's data rows, as the fake's grid holds them now.
export function columnValues({
  fake,
  tableCase,
  name,
}: {
  fake: FakeSheetsService;
  tableCase: TableCase;
  name: ValueTypesColumnName;
}): unknown[] {
  return fake.grid
    .sheet(valueTypesGid)
    .values()
    .slice(topDataRowIndex)
    .map((row) => row[colOf(tableCase, name)]);
}

// A send over the fake, its run, and the restore its undo line names.
export interface SentCase {
  fake: FakeSheetsService;
  sent: UndoableSend["sent"];
  restore: UndoableSend["restore"];
}

interface OverwritingSend extends SentCase {
  dryRun: UndoableSend["dryRun"];
}

// The send's report marks the cell's group unrestorable, and its undo lines don't name it again.
export function expectMarkedUnrestorable(
  { output }: SentCase["sent"],
  cell: string,
): void {
  const lines = output.split("\n");
  const marks = lines.flatMap((line, index) =>
    line.startsWith(`${cell}  `) ? [lines[index + 1]] : [],
  );
  expect(marks).toEqual([`  ${heldMarks.unrestorable}`]);
  const undoLines = output.slice(output.indexOf("undo: "));
  expect(undoLines).not.toContain(cell);
}

export const bodyRows: ValueTypesBodyRow[] = [
  { id: "r:vty:apple", stringValue: "Apple", checkbox: true },
  { id: "r:vty:pear", stringValue: "Pear", checkbox: true },
];

export function writeCell({
  rowIndex,
  colIndex,
  userEnteredValue,
}: {
  rowIndex: number;
  colIndex: number;
  userEnteredValue: GoogleAppsScript.Sheets.Schema.ExtendedValue;
}): GoogleRequest {
  return writeSheetCell(
    { sheetGid: valueTypesGid, rowIndex, colIndex },
    userEnteredValue,
  );
}

export function writeSheetCell(
  { sheetGid, rowIndex, colIndex }: GridCell,
  userEnteredValue: GoogleAppsScript.Sheets.Schema.ExtendedValue,
): GoogleRequest {
  return {
    updateCells: {
      range: {
        sheetId: sheetGid,
        startRowIndex: rowIndex,
        endRowIndex: rowIndex + 1,
        startColumnIndex: colIndex,
        endColumnIndex: colIndex + 1,
      },
      rows: [{ values: [{ userEnteredValue }] }],
      fields: "userEnteredValue",
    },
  };
}

// What the send writes to Text, and to Checkbox as false, on its first rows.
interface ChoreWrites {
  rowCount: number;
  text: string;
}

// Reads Text and Checkbox, then overwrites both on its rows, which the gate holds.
function overwriteChoreSource(
  tableCase: TableCase,
  { rowCount, text }: ChoreWrites,
): string {
  const bodyIndexes = Array.from({ length: rowCount }, (_, index) => index);
  const requests = bodyIndexes.flatMap((bodyIndex) => [
    writeCell({
      rowIndex: topDataRowIndex + bodyIndex,
      colIndex: colOf(tableCase, "stringValue"),
      userEnteredValue: {
        stringValue: text,
      },
    }),
    writeCell({
      rowIndex: topDataRowIndex + bodyIndex,
      colIndex: colOf(tableCase, "checkbox"),
      userEnteredValue: {
        boolValue: false,
      },
    }),
  ]);
  return `
import { googleRawRequest } from ${srcModule("00_Source/GoogleSheets/GoogleSheetsAPI.ts")};
import { SpreadsheetRaw } from ${srcModule("02_SpreadsheetRaw/SpreadsheetRaw.ts")};

export const overwrite = {
  description: "overwrites Text and Checkbox",
  action(ss) {
    ss.table("valueTypes").prepFetchColumnsFull("stringValue", "checkbox");
    ss.fetchAllPrepped();
    const raw = SpreadsheetRaw.init();
    for (const request of ${JSON.stringify(requests)}) {
      raw.gatherRawOperation(googleRawRequest(request));
    }
    raw.batchUpdateGSheets();
  },
};
`;
}

export interface OverwritingSendProps {
  rows?: ValueTypesBodyRow[];
  // Spare blank rows below the Table, as a live tab keeps; the fake otherwise sizes its grid to the Table.
  spareRowCount?: number;
  // The send writes its rows from the top: every row, as "Overwritten", by default.
  written?: Partial<ChoreWrites>;
}

export async function overwritingSend(
  tableCase: TableCase,
  { rows = bodyRows, spareRowCount = 0, written }: OverwritingSendProps = {},
): Promise<OverwritingSend> {
  const sheet = valueTypesTableSheet(rows, tableCase);
  const spareRows = Array.from({ length: spareRowCount }, () => []);
  const fake = stubSheetsService({
    sheets: [{ ...sheet, rows: [...(sheet.rows ?? []), ...spareRows] }],
  });
  const { dryRun, sent, restore } = await undoableSendOver({
    sheetsConfig: choreSheetsConfig({
      name: "overwrite",
      source: overwriteChoreSource(tableCase, {
        rowCount: rows.length,
        text: "Overwritten",
        ...written,
      }),
    }),
    transport: fakeSheetsHttpTransport(fake),
    chore: "overwrite",
  });
  return { fake, dryRun, sent, restore };
}

export function edit(fake: FakeSheetsService, requests: GoogleRequest[]): void {
  fake.sheets.Spreadsheets.batchUpdate({ requests }, "spreadsheet-under-test");
}

// The Table's data rows sorted by row ID, last first.
export function reorderRows(rowCount: number): GoogleRequest {
  return {
    sortRange: {
      range: {
        sheetId: valueTypesGid,
        startRowIndex: topDataRowIndex,
        endRowIndex: topDataRowIndex + rowCount,
        startColumnIndex: 0,
        endColumnIndex: withRowIds.columnNames.length,
      },
      sortSpecs: [
        { dimensionIndex: colOf(withRowIds, "id"), sortOrder: "DESCENDING" },
      ],
    },
  };
}

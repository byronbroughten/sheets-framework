// The scripts project installs no configs, and valueTypesTableSheet reads them as it loads; each test imports them first too.
import "../dev/installDevConfigs.ts";

import { tableLayout } from "../src/01_SpreadsheetSchema/tableLayout.ts";
import { fakeSheetsHttpTransport } from "../src/testSupport/fakeSheetsHttpTransport.ts";
import {
  type FakeSheetsService,
  stubSheetsService,
} from "../src/testSupport/fakeSheetsService.ts";
import {
  type ValueTypesBodyRow,
  type ValueTypesColumnName,
  valueTypesColumnNames,
  valueTypesGid,
  valueTypesTableSheet,
} from "../src/testSupport/valueTypesTableSheet.ts";
import {
  choreSheetsConfig,
  type ConfirmedSend,
  confirmedSendOver,
  srcModule,
} from "./choreFixture.ts";

type GoogleRequest = GoogleAppsScript.Sheets.Schema.Request;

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

// A confirmed send over the fake, and the restore its undo line names.
export interface SentCase {
  fake: FakeSheetsService;
  restore: ConfirmedSend["restore"];
}

export const bodyRows: ValueTypesBodyRow[] = [
  { id: "r:vty:apple", stringValue: "Apple", checkbox: true },
  { id: "r:vty:pear", stringValue: "Pear", checkbox: true },
];

export function writeCell(
  rowIndex: number,
  colIndex: number,
  userEnteredValue: GoogleAppsScript.Sheets.Schema.ExtendedValue,
): GoogleRequest {
  return {
    updateCells: {
      range: {
        sheetId: valueTypesGid,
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

// Text and Checkbox overwritten on every row, which the gate holds.
function overwrites(
  tableCase: TableCase,
  rows: ValueTypesBodyRow[],
): GoogleRequest[] {
  return rows.flatMap((_, bodyIndex) => [
    writeCell(topDataRowIndex + bodyIndex, colOf(tableCase, "stringValue"), {
      stringValue: "Overwritten",
    }),
    writeCell(topDataRowIndex + bodyIndex, colOf(tableCase, "checkbox"), {
      boolValue: false,
    }),
  ]);
}

// Reads Text and Checkbox, then sends each batch of requests as a flush of its own.
function overwriteChoreSource(flushes: GoogleRequest[][]): string {
  return `
import { googleRawRequest } from ${srcModule("00_Source/GoogleSheets/GoogleSheetsAPI.ts")};
import { SpreadsheetRaw } from ${srcModule("02_SpreadsheetRaw/SpreadsheetRaw.ts")};

export const overwrite = {
  description: "overwrites Text and Checkbox on every row",
  action(ss) {
    ss.table("valueTypes").prepFetchColumnsFull("stringValue", "checkbox");
    ss.fetchAllPrepped();
    const raw = SpreadsheetRaw.init();
    for (const requests of ${JSON.stringify(flushes)}) {
      for (const request of requests) {
        raw.gatherRawOperation(googleRawRequest(request));
      }
      raw.batchUpdateGSheets();
    }
  },
};
`;
}

export interface OverwritingSendProps {
  tableCase: TableCase;
  rows?: ValueTypesBodyRow[];
  // Flushes the chore sends after the overwrite, each a batch of requests.
  laterFlushes?: GoogleRequest[][];
}

// Spare blank rows below the Table, as a live tab keeps; the fake otherwise sizes its grid to the Table.
export async function overwritingSend({
  tableCase,
  rows = bodyRows,
  laterFlushes = [],
}: OverwritingSendProps): Promise<
  SentCase & Pick<ConfirmedSend, "sent" | "sheetsConfig" | "snapshotPath">
> {
  const fake = stubSheetsService({
    sheets: [valueTypesTableSheet(rows, tableCase)],
  });
  const { sent, sheetsConfig, snapshotPath, restore } = await confirmedSendOver(
    {
      sheetsConfig: choreSheetsConfig({
        name: "overwrite",
        source: overwriteChoreSource([
          overwrites(tableCase, rows),
          ...laterFlushes,
        ]),
      }),
      transport: fakeSheetsHttpTransport(fake),
      chore: "overwrite",
    },
  );
  return { fake, sent, sheetsConfig, snapshotPath, restore };
}

export function columnValues(
  fake: FakeSheetsService,
  tableCase: TableCase,
  name: ValueTypesColumnName,
): unknown[] {
  return fake.grid
    .sheet(valueTypesGid)
    .values()
    .slice(topDataRowIndex)
    .map((row) => row[colOf(tableCase, name)]);
}

// A person's edit after the send, past the gate.
export function edit(fake: FakeSheetsService, requests: GoogleRequest[]): void {
  fake.sheets.Spreadsheets.batchUpdate({ requests }, "spreadsheet-under-test");
}

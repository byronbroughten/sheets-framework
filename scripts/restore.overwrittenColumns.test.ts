// The scripts project installs no configs, and valueTypesTableSheet reads them as it loads.
import "../dev/installDevConfigs.ts";

import { afterEach, describe, expect, it, vi } from "vitest";

import { fakeSheetsHttpTransport } from "../src/testSupport/fakeSheetsHttpTransport.ts";
import {
  type FakeSheetsService,
  stubSheetsService,
} from "../src/testSupport/fakeSheetsService.ts";
import {
  type ValueTypesBodyRow,
  type ValueTypesColumnName,
  valueTypesGid,
  valueTypesTableSheet,
} from "../src/testSupport/valueTypesTableSheet.ts";
import {
  choreSheetsConfig,
  type ConfirmedSend,
  confirmedSendOver,
  srcModule,
} from "./choreFixture.ts";
import {
  colOf,
  type SentCase,
  type TableCase,
  topDataRowIndex,
  withoutRowIds,
  withRowIds,
} from "./restoreFixture.ts";

type GoogleRequest = GoogleAppsScript.Sheets.Schema.Request;

afterEach(() => {
  vi.unstubAllEnvs();
});

const bodyRows: ValueTypesBodyRow[] = [
  { id: "r:vty:apple", stringValue: "Apple", checkbox: true },
  { id: "r:vty:pear", stringValue: "Pear", checkbox: true },
];

function writeCell(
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

// Reads Text and Checkbox, then overwrites both on every row, which the gate holds.
function overwriteChoreSource(
  tableCase: TableCase,
  rows: ValueTypesBodyRow[],
): string {
  const requests = rows.flatMap((_, bodyIndex) => [
    writeCell(topDataRowIndex + bodyIndex, colOf(tableCase, "stringValue"), {
      stringValue: "Overwritten",
    }),
    writeCell(topDataRowIndex + bodyIndex, colOf(tableCase, "checkbox"), {
      boolValue: false,
    }),
  ]);
  return `
import { googleRawRequest } from ${srcModule("00_Source/GoogleSheets/GoogleSheetsAPI.ts")};
import { SpreadsheetRaw } from ${srcModule("02_SpreadsheetRaw/SpreadsheetRaw.ts")};

export const overwrite = {
  description: "overwrites Text and Checkbox on every row",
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

// Spare blank rows below the Table, as a live tab keeps; the fake otherwise sizes its grid to the Table.
async function overwritingSend(
  tableCase: TableCase,
  rows: ValueTypesBodyRow[] = bodyRows,
): Promise<SentCase & Pick<ConfirmedSend, "sent">> {
  const fake = stubSheetsService({
    sheets: [valueTypesTableSheet(rows, tableCase)],
  });
  const { sent, restore } = await confirmedSendOver({
    sheetsConfig: choreSheetsConfig({
      name: "overwrite",
      source: overwriteChoreSource(tableCase, rows),
    }),
    transport: fakeSheetsHttpTransport(fake),
    chore: "overwrite",
  });
  return { fake, sent, restore };
}

function columnValues(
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

function edit(fake: FakeSheetsService, requests: GoogleRequest[]): void {
  fake.sheets.Spreadsheets.batchUpdate({ requests }, "spreadsheet-under-test");
}

function insertRowAbove(rowIndex: number): GoogleRequest {
  return {
    insertDimension: {
      range: {
        sheetId: valueTypesGid,
        dimension: "ROWS",
        startIndex: rowIndex,
        endIndex: rowIndex + 1,
      },
    },
  };
}

function deleteRow(rowIndex: number): GoogleRequest {
  return {
    deleteDimension: {
      range: {
        sheetId: valueTypesGid,
        dimension: "ROWS",
        startIndex: rowIndex,
        endIndex: rowIndex + 1,
      },
    },
  };
}

describe("restore of an overwriting send's snapshot", () => {
  it("puts each saved column back on its rows, matched by row ID", async () => {
    const { fake, restore } = await overwritingSend(withRowIds);
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Overwritten",
      "Overwritten",
    ]);

    const { output, exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Apple",
      "Pear",
    ]);
    expect(columnValues(fake, withRowIds, "checkbox")).toEqual([true, true]);
    expect(output).toContain("restored:");
  });

  it("leaves a Table without an ID column to version history, since no row can be keyed", async () => {
    const { fake, sent, restore } = await overwritingSend(withoutRowIds);

    await restore();

    expect(sent.output).toContain(
      "undone only by the spreadsheet's version history:",
    );
    expect(columnValues(fake, withoutRowIds, "stringValue")).toEqual([
      "Overwritten",
      "Overwritten",
    ]);
  });

  it("lists no recreated column when no column was deleted", async () => {
    const { restore } = await overwritingSend(withRowIds);

    const { output } = await restore();

    expect(output).not.toContain(
      "recreated, its column type, data validation and number format left to the spreadsheet's version history:",
    );
  });

  it("leaves a row with no row ID to version history, as the send's undo lines say, and restores the rest", async () => {
    const { fake, sent, restore } = await overwritingSend(withRowIds, [
      { id: "r:vty:apple", stringValue: "Apple", checkbox: true },
      { stringValue: "Pear", checkbox: true },
    ]);

    await restore();

    expect(sent.output).toContain(
      [
        "undone only by the spreadsheet's version history:",
        "  valueTypes › String value  the send overwrites or deletes entered data in 1 cell:",
        `    row ${topDataRowIndex + 2}  ""Pear""  → ""Overwritten""`,
      ].join("\n"),
    );
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Apple",
      "Overwritten",
    ]);
  });
});

describe("restore when rows moved since the send", () => {
  it("puts each value onto its row ID's new row", async () => {
    const { fake, restore } = await overwritingSend(withRowIds);
    edit(fake, [insertRowAbove(topDataRowIndex)]);

    const { exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(columnValues(fake, withRowIds, "id")).toEqual([
      null,
      "r:vty:apple",
      "r:vty:pear",
    ]);
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      null,
      "Apple",
      "Pear",
    ]);
  });

  it("lists a saved row whose row ID is gone as left to version history", async () => {
    const { fake, restore } = await overwritingSend(withRowIds);
    edit(fake, [deleteRow(topDataRowIndex)]);

    const { output } = await restore();

    expect(columnValues(fake, withRowIds, "stringValue")).toEqual(["Pear"]);
    expect(output).toContain(
      "left to the spreadsheet's version history, with no row to land on:",
    );
    expect(output).toContain("row ID r:vty:apple");
  });
});

describe("restore when rows it would write share a row ID", () => {
  it("writes nothing, exits nonzero and names the row ID and its rows", async () => {
    const { fake, restore } = await overwritingSend(withRowIds);
    // A person copied Apple's row ID onto Pear's row.
    edit(fake, [
      writeCell(topDataRowIndex + 1, colOf(withRowIds, "id"), {
        stringValue: "r:vty:apple",
      }),
    ]);
    const before = fake.grid.sheet(valueTypesGid).values();

    const { output, exitCode } = await restore();

    expect(exitCode).toBe(1);
    expect(output).toContain("RESTORE STOPPED — nothing was written.");
    expect(output).toContain(
      `RESTORE STOPPED — nothing was written. Two or more rows hold each of these row IDs, so restore can't tell which row a saved value belongs on:\n  Value Types › valueTypes › r:vty:apple (rows ${topDataRowIndex + 1}, ${topDataRowIndex + 2})\nGive each`,
    );
    expect(fake.grid.sheet(valueTypesGid).values()).toEqual(before);
  });
});

describe("restore when a saved column's tab is gone", () => {
  it("lists each of its columns as not restored", async () => {
    const { fake, restore } = await overwritingSend(withRowIds);
    edit(fake, [{ deleteSheet: { sheetId: valueTypesGid } }]);

    const { output, exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(output).toContain("not restored, its tab or Table is gone:");
    expect(output).toContain("  Value Types › Checkbox (c:vty:checkbox)");
  });
});

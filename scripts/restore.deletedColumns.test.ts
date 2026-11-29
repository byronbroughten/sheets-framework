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

afterEach(() => {
  vi.unstubAllEnvs();
});

const bodyRows: ValueTypesBodyRow[] = [
  { id: "r:vty:apple", stringValue: "Apple", checkbox: true },
  { id: "r:vty:pear", stringValue: "Pear", checkbox: false },
];

// Reads the named columns, then deletes them through the framework, rightmost first so each index holds.
function deleteChoreSource(
  tableCase: TableCase,
  names: ValueTypesColumnName[],
): string {
  const colIndexes = names
    .map((name) => colOf(tableCase, name))
    .toSorted((a, b) => b - a);
  return `
export const remove = {
  description: "deletes columns of Value Types",
  action(ss) {
    ss.table("valueTypes").prepFetchColumnsFull(...${JSON.stringify(names)});
    ss.fetchAllPrepped();
    const table = ss.table("valueTypes").raw;
    for (const colIndex of ${JSON.stringify(colIndexes)}) {
      table.deleteColumn(colIndex);
    }
    ss.batchUpdateGSheets();
  },
};
`;
}

interface DeletingSend extends SentCase {
  gridBefore: unknown[][];
}

async function deletingSend(
  tableCase: TableCase,
  names: ValueTypesColumnName[],
): Promise<DeletingSend> {
  const fake = stubSheetsService({
    sheets: [valueTypesTableSheet(bodyRows, tableCase)],
  });
  const gridBefore = fake.grid.sheet(valueTypesGid).values();
  const { restore } = await confirmedSendOver({
    sheetsConfig: choreSheetsConfig({
      name: "remove",
      source: deleteChoreSource(tableCase, names),
    }),
    transport: fakeSheetsHttpTransport(fake),
    chore: "remove",
  });
  expect(fake.grid.sheet(valueTypesGid).values()).not.toEqual(gridBefore);
  return { fake, gridBefore, restore };
}

function tableColumnCount(fake: FakeSheetsService): number {
  const range = fake.grid.sheet(valueTypesGid).tables[0]?.range ?? {};
  return (range.endColumnIndex ?? 0) - (range.startColumnIndex ?? 0);
}

describe("restore of a deleting send's snapshot", () => {
  it("recreates the column where it was, head rows and column ID included, its values on their rows matched by row ID", async () => {
    const { fake, gridBefore, restore } = await deletingSend(withRowIds, [
      "stringValue",
    ]);

    const { output, exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(fake.grid.sheet(valueTypesGid).values()).toEqual(gridBefore);
    expect(tableColumnCount(fake)).toBe(withRowIds.columnNames.length);
    expect(output).toContain("restored:");
    expect(output).not.toContain("not restored");
  });

  it("leaves a deleted column of a Table without an ID column to version history, recreating nothing", async () => {
    const { fake, restore } = await deletingSend(withoutRowIds, ["checkbox"]);
    const columnCountBefore = tableColumnCount(fake);

    const { exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(tableColumnCount(fake)).toBe(columnCountBefore);
  });

  it("recreates the Table's last column, widening the Table again", async () => {
    const lastName = withRowIds.columnNames.at(-1) ?? "id";
    const { fake, gridBefore, restore } = await deletingSend(withRowIds, [
      lastName,
    ]);

    await restore();

    expect(fake.grid.sheet(valueTypesGid).values()).toEqual(gridBefore);
    expect(tableColumnCount(fake)).toBe(withRowIds.columnNames.length);
  });

  it("brings two deleted columns of one Table back in their pre-send order", async () => {
    const { fake, gridBefore, restore } = await deletingSend(withRowIds, [
      "stringValue",
      "checkbox",
    ]);

    const { output } = await restore();

    expect(fake.grid.sheet(valueTypesGid).values()).toEqual(gridBefore);
    expect(output).not.toContain("not restored");
  });
});

// Deletes String value in one flush, then overwrites Checkbox, one column left of where the read saw it, in the next.
const deleteThenOverwriteSource = `
import { googleRawRequest } from ${srcModule("00_Source/GoogleSheets/GoogleSheetsAPI.ts")};
import { SpreadsheetRaw } from ${srcModule("02_SpreadsheetRaw/SpreadsheetRaw.ts")};

export const shift = {
  description: "deletes String value, then overwrites Checkbox",
  action(ss) {
    ss.table("valueTypes").prepFetchColumnsFull("stringValue", "checkbox");
    ss.fetchAllPrepped();
    ss.table("valueTypes").raw.deleteColumn(${colOf(withRowIds, "stringValue")});
    ss.batchUpdateGSheets();
    const raw = SpreadsheetRaw.init();
    for (const rowIndex of [${topDataRowIndex}, ${topDataRowIndex + 1}]) {
      const colIndex = ${colOf(withRowIds, "checkbox") - 1};
      raw.gatherRawOperation(googleRawRequest({
        updateCells: {
          range: { sheetId: ${valueTypesGid}, startRowIndex: rowIndex, endRowIndex: rowIndex + 1, startColumnIndex: colIndex, endColumnIndex: colIndex + 1 },
          rows: [{ values: [{ userEnteredValue: { boolValue: true } }] }],
          fields: "userEnteredValue",
        },
      }));
    }
    raw.batchUpdateGSheets();
  },
};
`;

describe("restore of a send whose first flush shifted cells", () => {
  it("puts back every saved cell, the later flush's included, with none left to version history", async () => {
    const fake = stubSheetsService({
      sheets: [valueTypesTableSheet(bodyRows, withRowIds)],
    });
    const gridBefore = fake.grid.sheet(valueTypesGid).values();
    const { sent, restore } = await confirmedSendOver({
      sheetsConfig: choreSheetsConfig({
        name: "shift",
        source: deleteThenOverwriteSource,
      }),
      transport: fakeSheetsHttpTransport(fake),
      chore: "shift",
    });

    const { exitCode } = await restore();

    expect(sent.output).not.toContain("version history");
    expect(exitCode).toBeUndefined();
    expect(fake.grid.sheet(valueTypesGid).values()).toEqual(gridBefore);
  });
});

describe("restore of a deleting send, naming what a recreated column lacks", () => {
  it("lists each recreated column under a heading leaving its type, validation and format to version history", async () => {
    const { restore } = await deletingSend(withRowIds, [
      "stringValue",
      "checkbox",
    ]);

    const { output } = await restore();

    const lines = output.split("\n");
    const heading = lines.indexOf(
      "recreated, its column type, data validation and number format left to the spreadsheet's version history:",
    );
    expect(heading).toBeGreaterThan(-1);
    // Leftmost first: the recreator works in saved column order.
    expect(lines.slice(heading + 1, heading + 3)).toEqual([
      "  Value Types › String value",
      "  Value Types › Checkbox",
    ]);
  });
});

describe("restore of a deleting send when rows moved since", () => {
  it("recreates the column with each value on the row holding its row ID", async () => {
    const { fake, restore } = await deletingSend(withRowIds, ["stringValue"]);
    fake.sheets.Spreadsheets.batchUpdate(
      {
        requests: [
          {
            insertDimension: {
              range: {
                sheetId: valueTypesGid,
                dimension: "ROWS",
                startIndex: topDataRowIndex,
                endIndex: topDataRowIndex + 1,
              },
            },
          },
        ],
      },
      "spreadsheet-under-test",
    );

    const { exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    const stringValueCol = colOf(withRowIds, "stringValue");
    expect(
      fake.grid
        .sheet(valueTypesGid)
        .values()
        .slice(topDataRowIndex)
        .map((row) => row[stringValueCol]),
    ).toEqual([null, "Apple", "Pear"]);
    expect(tableColumnCount(fake)).toBe(withRowIds.columnNames.length);
  });
});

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
import { choreSheetsConfig, confirmedSendOver } from "./choreFixture.ts";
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

function dataValues(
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

  it("recreates the column's head rows on a Table without an ID column, writing no value and naming each by its sheet row", async () => {
    const { fake, gridBefore, restore } = await deletingSend(withoutRowIds, [
      "checkbox",
    ]);

    const { output, exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(
      fake.grid.sheet(valueTypesGid).values().slice(0, topDataRowIndex),
    ).toEqual(gridBefore.slice(0, topDataRowIndex));
    expect(dataValues(fake, withoutRowIds, "checkbox")).toEqual([null, null]);
    expect(tableColumnCount(fake)).toBe(withoutRowIds.columnNames.length);
    expect(output).toContain(
      `  Value Types › Checkbox, row ${topDataRowIndex + 1}`,
    );
    expect(output).toContain(
      `  Value Types › Checkbox, row ${topDataRowIndex + 2}`,
    );
  });

  it("recreates the Table's first column, its ID column, widening the Table again; no row holds the saved row IDs, so each is named", async () => {
    const firstName = withRowIds.columnNames[0] ?? "id";
    expect(firstName).toBe("id");
    const { fake, gridBefore, restore } = await deletingSend(withRowIds, [
      firstName,
    ]);

    const { output } = await restore();

    expect(
      fake.grid.sheet(valueTypesGid).values().slice(0, topDataRowIndex),
    ).toEqual(gridBefore.slice(0, topDataRowIndex));
    expect(dataValues(fake, withRowIds, "id")).toEqual([null, null]);
    expect(dataValues(fake, withRowIds, "stringValue")).toEqual([
      "Apple",
      "Pear",
    ]);
    expect(tableColumnCount(fake)).toBe(withRowIds.columnNames.length);
    expect(output).toContain("  Value Types › ID, row ID r:vty:apple");
    expect(output).toContain("  Value Types › ID, row ID r:vty:pear");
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

describe("restore of a deleting send when a row was added since", () => {
  it("recreates the column, its values on the rows holding their row IDs below the added row", async () => {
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

    const { output, exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(dataValues(fake, withRowIds, "id")).toEqual([
      null,
      "r:vty:apple",
      "r:vty:pear",
    ]);
    expect(dataValues(fake, withRowIds, "stringValue")).toEqual([
      null,
      "Apple",
      "Pear",
    ]);
    expect(tableColumnCount(fake)).toBe(withRowIds.columnNames.length);
    expect(output).not.toContain("with no row to land on");
  });
});

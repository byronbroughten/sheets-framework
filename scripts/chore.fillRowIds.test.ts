// The scripts project installs no configs, and valueTypesTableSheet reads them as it loads.
import "../dev/installDevConfigs.ts";

import { describe, expect, it } from "vitest";

import { installedConfigs } from "../src/01_SpreadsheetSchema/configReaders/configRegister.ts";
import { getTableTraitByName } from "../src/01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { fakeSheetsHttpTransport } from "../src/testSupport/fakeSheetsHttpTransport.ts";
import {
  type FakeSheetProperties,
  type FakeSheetsService,
  stubSheetsService,
} from "../src/testSupport/fakeSheetsService.ts";
import { fakeTables } from "../src/testSupport/fakeSheetsService/fakeTables.ts";
import {
  type FakeBodyRow,
  fakeTableSheet,
} from "../src/testSupport/fakeSheetsService/fakeTableSheet.ts";
import {
  type ValueTypesBodyRow,
  valueTypesColumnNames,
  valueTypesGid,
  valueTypesTableSheet,
} from "../src/testSupport/valueTypesTableSheet.ts";
import {
  choreSheetsConfig,
  confirmedSendOver,
  runChoreOver,
} from "./choreFixture.ts";

// Reads a column, then appends one to Value Types: a flush the gate lets through.
const appendNoteChoreSource = `
export const appendNote = {
  description: "appends a Note column to Value Types",
  action(ss) {
    const table = ss.table("valueTypes");
    table.prepFetchColumnsFull("stringValue");
    ss.fetchAllPrepped();
    table.raw.appendColumn({ columnId: "c:vty:note", header: "Note" });
    ss.batchUpdateGSheets();
  },
};
`;

// Its second flush appends a row, whose ID the first flush's fill can't have reached.
const twoFlushChoreSource = `
export const twoFlushes = {
  description: "fills a blank text cell, then appends a row, in Value Types",
  action(ss) {
    const table = ss.table("valueTypes");
    table.prepFetchColumnsFull("stringValue");
    ss.fetchAllPrepped();
    table.row(0).updateValues({ stringValue: "Filled" });
    ss.batchUpdateGSheets();
    table.raw.appendDataRow();
    ss.batchUpdateGSheets();
  },
};
`;

// Overwrites entered data, which the gate holds until a token covers it.
const renameItemChoreSource = `
export const renameItem = {
  description: "renames the first Value Types row",
  action(ss) {
    const table = ss.table("valueTypes");
    table.prepFetchColumnsFull("stringValue");
    ss.fetchAllPrepped();
    table.row(0).updateValues({ stringValue: "Renamed" });
    ss.batchUpdateGSheets();
  },
};
`;

const origin = fakeTables.origin({});
const itemGid = getTableTraitByName("item", "sheetGid");

function valueTypesIds(fake: FakeSheetsService, rowCount: number): unknown[] {
  return bodyColumn(fake, {
    sheetGid: valueTypesGid,
    columnIndex: valueTypesColumnNames().indexOf("id"),
    rowCount,
  });
}

interface BodyColumnProps {
  sheetGid: number;
  columnIndex: number;
  rowCount: number;
}

function bodyColumn(
  fake: FakeSheetsService,
  { sheetGid, columnIndex, rowCount }: BodyColumnProps,
): unknown[] {
  const values = fake.grid.sheet(sheetGid).values();
  return Array.from(
    { length: rowCount },
    (_, rowIndex) =>
      values[origin.sheetRowIndex(rowIndex)]?.[
        origin.sheetColIndex(columnIndex)
      ] ?? "",
  );
}

type ItemColumnName = "id" | "name";

function itemTableSheet(
  bodyRows: readonly FakeBodyRow<ItemColumnName>[],
): FakeSheetProperties {
  return fakeTableSheet.build({
    sheetId: itemGid,
    title: "Item",
    tableId: "item",
    name: "Item",
    columnConfigs: installedConfigs().columnConfigs.item,
    columnNames: ["id", "name"],
    bodyRows,
  });
}

function stubOf(
  valueTypesRows: readonly ValueTypesBodyRow[],
  extraSheets: FakeSheetProperties[] = [],
): FakeSheetsService {
  return stubSheetsService({
    sheets: [valueTypesTableSheet(valueTypesRows), ...extraSheets],
  });
}

const rowIdPattern = /^r:vty:\S+$/;

describe("a chore's send fills blank row IDs in its first flush", () => {
  it("fills every blank ID with the Table's prefix and leaves existing IDs alone", async () => {
    const fake = stubOf([
      { id: "r:vty:kept", stringValue: "Kept" },
      { stringValue: "Blank" },
      {},
    ]);

    const sent = await runChoreOver({
      sheetsConfig: choreSheetsConfig({
        name: "appendNote",
        source: appendNoteChoreSource,
      }),
      transport: fakeSheetsHttpTransport(fake),
      argv: ["appendNote", "--send"],
    });

    expect(sent.exitCode, sent.output).toBeUndefined();
    const [kept, ...filled] = valueTypesIds(fake, 3);
    expect(kept).toBe("r:vty:kept");
    expect(filled).toEqual([
      expect.stringMatching(rowIdPattern),
      expect.stringMatching(rowIdPattern),
    ]);
    expect(new Set(filled).size).toBe(2);
  });

  it("fills blank IDs on another API-access Table too", async () => {
    const fake = stubOf(
      [{ id: "r:vty:kept" }],
      [itemTableSheet([{ name: "Widget" }])],
    );

    await runChoreOver({
      sheetsConfig: choreSheetsConfig({
        name: "appendNote",
        source: appendNoteChoreSource,
      }),
      transport: fakeSheetsHttpTransport(fake),
      argv: ["appendNote", "--send"],
    });

    expect(
      bodyColumn(fake, { sheetGid: itemGid, columnIndex: 0, rowCount: 1 }),
    ).toEqual([expect.stringMatching(/^r:itm:\S+$/)]);
  });

  it("fills nothing in a later flush", async () => {
    const fake = stubOf([{}]);

    const sent = await runChoreOver({
      sheetsConfig: choreSheetsConfig({
        name: "twoFlushes",
        source: twoFlushChoreSource,
      }),
      transport: fakeSheetsHttpTransport(fake),
      argv: ["twoFlushes", "--send"],
    });

    expect(sent.exitCode, sent.output).toBeUndefined();
    expect(valueTypesIds(fake, 2)).toEqual([
      expect.stringMatching(rowIdPattern),
      "",
    ]);
  });

  it("writes no ID on a dry run", async () => {
    const fake = stubOf([{ stringValue: "Blank" }]);

    await runChoreOver({
      sheetsConfig: choreSheetsConfig({
        name: "appendNote",
        source: appendNoteChoreSource,
      }),
      transport: fakeSheetsHttpTransport(fake),
      argv: ["appendNote"],
    });

    expect(valueTypesIds(fake, 1)).toEqual([""]);
  });

  it("adds no held item, so a dry run's token covers the send and its fill", async () => {
    const fake = stubOf([{ stringValue: "Item" }]);

    const { sent } = await confirmedSendOver({
      sheetsConfig: choreSheetsConfig({
        name: "renameItem",
        source: renameItemChoreSource,
      }),
      transport: fakeSheetsHttpTransport(fake),
      chore: "renameItem",
    });

    expect(sent.exitCode, sent.output).toBeUndefined();
    expect(valueTypesIds(fake, 1)).toEqual([
      expect.stringMatching(rowIdPattern),
    ]);
    expect(
      bodyColumn(fake, {
        sheetGid: valueTypesGid,
        columnIndex: valueTypesColumnNames().indexOf("stringValue"),
        rowCount: 1,
      }),
    ).toEqual(["Renamed"]);
  });
});

describe("a chore's send over duplicate row IDs", () => {
  it("stops before any flush when the chore writes to the Table", async () => {
    const fake = stubOf([
      { id: "r:vty:dup", stringValue: "First" },
      { stringValue: "Blank" },
      { id: "r:vty:dup", stringValue: "Second" },
    ]);
    const before = fake.grid.sheet(valueTypesGid).values();

    const sent = await runChoreOver({
      sheetsConfig: choreSheetsConfig({
        name: "appendNote",
        source: appendNoteChoreSource,
      }),
      transport: fakeSheetsHttpTransport(fake),
      argv: ["appendNote", "--send"],
    });

    expect(sent.exitCode).toBe(1);
    expect(fake.grid.sheet(valueTypesGid).values()).toEqual(before);
    expect(sent.output).toContain("valueTypes");
    expect(sent.output).toContain(
      `r:vty:dup on sheet rows ${origin.rowNumber(0)}, ${origin.rowNumber(2)}`,
    );
  });

  it("sends when the duplicates are on a Table the chore doesn't write to", async () => {
    const fake = stubOf(
      [{ stringValue: "Blank" }],
      [itemTableSheet([{ id: "r:itm:dup" }, { id: "r:itm:dup" }])],
    );

    const sent = await runChoreOver({
      sheetsConfig: choreSheetsConfig({
        name: "appendNote",
        source: appendNoteChoreSource,
      }),
      transport: fakeSheetsHttpTransport(fake),
      argv: ["appendNote", "--send"],
    });

    expect(sent.exitCode, sent.output).toBeUndefined();
    expect(valueTypesIds(fake, 1)).toEqual([
      expect.stringMatching(rowIdPattern),
    ]);
  });
});

// The scripts project installs no configs, and valueTypesTableSheet reads them as it loads.
import "../dev/installDevConfigs.ts";

import { describe, expect, it } from "vitest";

import { expectedSheetLayout } from "../src/testSupport/expectedSheetLayout.ts";
import { fakeSheetsHttpTransport } from "../src/testSupport/fakeSheetsHttpTransport.ts";
import {
  type FakeSheetsService,
  stubSheetsService,
} from "../src/testSupport/fakeSheetsService.ts";
import {
  filledValueTypesRow,
  valueTypesColumnNames,
  valueTypesGid,
  valueTypesTableSheet,
} from "../src/testSupport/valueTypesTableSheet.ts";
import { choreSheetsConfig, runChoreOver } from "./choreFixture.ts";

// A chore that reads a column, then writes only into blank cells, which the gate lets through.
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

const sheetsConfig = choreSheetsConfig({
  name: "appendNote",
  source: appendNoteChoreSource,
});

describe("a chore's --send over the fake Sheets transport", () => {
  it("leaves its write on the fake spreadsheet's grid", async () => {
    const fake = stubSheetsService({
      sheets: [valueTypesTableSheet([filledValueTypesRow])],
    });
    const columnCount = fake.grid.sheet(valueTypesGid).columnCount;

    const sent = await runChoreOver({
      sheetsConfig,
      transport: fakeSheetsHttpTransport(fake),
      argv: ["appendNote", "--send"],
    });

    const sheet = fake.grid.sheet(valueTypesGid);
    expect(sent.exitCode).toBeUndefined();
    expect(sheet.columnCount).toBe(columnCount + 1);
    expect(sheet.values().map((row) => row[columnCount])).toEqual(
      expect.arrayContaining(["c:vty:note", "Note"]),
    );
  });

  function idCells(fake: FakeSheetsService): unknown[] {
    const idColIndex =
      expectedSheetLayout.startTableColIndex +
      valueTypesColumnNames().indexOf("id");
    return fake.grid
      .sheet(valueTypesGid)
      .values()
      .slice(expectedSheetLayout.topDataRowIndex)
      .map((row) => row[idColIndex] ?? null);
  }

  it("fills each blank row ID in the chore's first flush, leaving every existing ID as it was", async () => {
    const fake = stubSheetsService({
      sheets: [
        valueTypesTableSheet([filledValueTypesRow, { stringValue: "Rent" }]),
      ],
    });
    const transport = fakeSheetsHttpTransport(fake);
    let batchUpdates = 0;

    const sent = await runChoreOver({
      sheetsConfig,
      transport: (request) => {
        if (request.url.includes(":batchUpdate")) batchUpdates++;
        return transport(request);
      },
      argv: ["appendNote", "--send"],
    });

    expect(sent.exitCode).toBeUndefined();
    expect(batchUpdates).toBe(1);
    expect(idCells(fake)).toEqual([
      "r:vty:filled",
      expect.stringMatching(/^r:vty:.{7}$/),
    ]);
  });

  it("refuses before any flush when a Table holds a row ID twice, naming the rows, and leaves the grid unchanged", async () => {
    const fake = stubSheetsService({
      sheets: [
        valueTypesTableSheet([
          filledValueTypesRow,
          { id: "r:vty:twice", stringValue: "A" },
          { id: "r:vty:twice", stringValue: "B" },
          { stringValue: "blank ID" },
        ]),
      ],
    });
    const before = JSON.stringify(fake.grid.sheet(valueTypesGid).values());

    const sent = await runChoreOver({
      sheetsConfig,
      transport: fakeSheetsHttpTransport(fake),
      argv: ["appendNote", "--send"],
    });

    const secondRowNumber = expectedSheetLayout.topDataRowIndex + 2;
    expect(sent.exitCode).toBe(1);
    expect(sent.output).toContain(
      `valueTypes: rows ${secondRowNumber} and ${secondRowNumber + 1} share the row ID r:vty:twice.`,
    );
    expect(JSON.stringify(fake.grid.sheet(valueTypesGid).values())).toBe(
      before,
    );
  });
});

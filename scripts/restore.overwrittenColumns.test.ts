// The scripts project installs no configs, and valueTypesTableSheet reads them as it loads.
import "../dev/installDevConfigs.ts";

import { afterEach, describe, expect, it, vi } from "vitest";

import type { GoogleRequest } from "../src/00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import {
  type ValueTypesBodyRow,
  valueTypesGid,
} from "../src/testSupport/valueTypesTableSheet.ts";
import {
  columnValues,
  edit,
  expectMarkedUnrestorable,
  overwritingSend,
  reorderRows,
  topDataRowIndex,
  withoutRowIds,
  withRowIds,
} from "./restoreFixture.ts";

afterEach(() => {
  vi.unstubAllEnvs();
});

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

describe("an overwriting chore's next step", () => {
  it("is a plain --send when restore undoes every held cell", async () => {
    const { fake, dryRun, sent } = await overwritingSend(withRowIds);

    expect(dryRun.output).not.toContain("Token ");
    expect(dryRun.output).toContain("Re-run with `-- --send` to apply.");
    expect(sent.exitCode).toBeUndefined();
    expect(
      columnValues({ fake, tableCase: withRowIds, name: "stringValue" }),
    ).toEqual(["Overwritten", "Overwritten"]);
  });

  it("is --confirm with the token when the send leaves cells to version history", async () => {
    const { dryRun } = await overwritingSend(withoutRowIds);

    expect(dryRun.output).toContain("Token ");
    expect(dryRun.output).not.toContain("Re-run with `-- --send` to apply.");
  });
});

describe("restore of an overwriting send's snapshot", () => {
  it("puts each saved column back on its rows, matched by row ID", async () => {
    const { fake, restore } = await overwritingSend(withRowIds);
    expect(
      columnValues({ fake, tableCase: withRowIds, name: "stringValue" }),
    ).toEqual(["Overwritten", "Overwritten"]);

    const { output, exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(
      columnValues({ fake, tableCase: withRowIds, name: "stringValue" }),
    ).toEqual(["Apple", "Pear"]);
    expect(
      columnValues({ fake, tableCase: withRowIds, name: "checkbox" }),
    ).toEqual([true, true]);
    expect(output).toContain("restored:");
  });

  it("writes nothing on a Table without an ID column, whose cells the send left to version history", async () => {
    const { fake, sent, restore } = await overwritingSend(withoutRowIds);
    expectMarkedUnrestorable(sent, "valueTypes › String value");

    const { exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(
      columnValues({ fake, tableCase: withoutRowIds, name: "stringValue" }),
    ).toEqual(["Overwritten", "Overwritten"]);
    expect(
      columnValues({ fake, tableCase: withoutRowIds, name: "checkbox" }),
    ).toEqual([false, false]);
  });

  it("lists no recreated column when no column was deleted", async () => {
    const { restore } = await overwritingSend(withRowIds);

    const { output } = await restore();

    expect(output).not.toContain(
      "recreated, its column type, data validation and number format left to the spreadsheet's version history:",
    );
  });

  it("puts a saved row back whose blank row ID the send filled", async () => {
    const { fake, restore } = await overwritingSend(withRowIds, {
      rows: [
        { id: "r:vty:apple", stringValue: "Apple", checkbox: true },
        { stringValue: "Pear", checkbox: true },
      ],
    });

    const { output, exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(
      columnValues({ fake, tableCase: withRowIds, name: "stringValue" }),
    ).toEqual(["Apple", "Pear"]);
    expect(
      columnValues({ fake, tableCase: withRowIds, name: "checkbox" }),
    ).toEqual([true, true]);
    expect(columnValues({ fake, tableCase: withRowIds, name: "id" })).toEqual([
      "r:vty:apple",
      expect.stringMatching(/^r:vty:/),
    ]);
    expect(output).not.toContain("with no row to land on");
  });
});

const threeRows: ValueTypesBodyRow[] = [
  { id: "r:vty:apple", stringValue: "Apple", checkbox: true },
  { id: "r:vty:pear", stringValue: "Pear", checkbox: true },
  { id: "r:vty:quince", stringValue: "Quince", checkbox: false },
];

describe("restore when rows moved since the send", () => {
  it("puts each saved value onto the row holding its row ID, after rows were reordered, added above and removed", async () => {
    const { fake, restore } = await overwritingSend(withRowIds, {
      rows: threeRows,
    });
    edit(fake, [reorderRows(threeRows.length)]);
    edit(fake, [insertRowAbove(topDataRowIndex)]);
    // Quince, pear, apple after the reorder, below the added row: pear's row goes.
    edit(fake, [deleteRow(topDataRowIndex + 2)]);

    const { output, exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(columnValues({ fake, tableCase: withRowIds, name: "id" })).toEqual([
      null,
      "r:vty:quince",
      "r:vty:apple",
    ]);
    expect(
      columnValues({ fake, tableCase: withRowIds, name: "stringValue" }),
    ).toEqual([null, "Quince", "Apple"]);
    expect(
      columnValues({ fake, tableCase: withRowIds, name: "checkbox" }),
    ).toEqual([null, false, true]);
    expect(output).toContain("  Value Types › String value, row ID r:vty:pear");
    expect(output).not.toContain("RESTORE STOPPED");
  });

  it("lists a saved row whose row ID is gone as left to version history", async () => {
    const { fake, restore } = await overwritingSend(withRowIds);
    edit(fake, [deleteRow(topDataRowIndex)]);

    const { output } = await restore();

    expect(
      columnValues({ fake, tableCase: withRowIds, name: "stringValue" }),
    ).toEqual(["Pear"]);
    expect(output).toContain(
      "left to the spreadsheet's version history, with no row to land on:",
    );
    expect(output).toContain("row ID r:vty:apple");
  });

  it("never writes a saved row onto a spare blank row below the Table", async () => {
    const { fake, restore } = await overwritingSend(withRowIds, {
      spareRowCount: 5,
    });
    edit(fake, [deleteRow(topDataRowIndex + 1)]);
    const rowCountBefore = fake.grid.sheet(valueTypesGid).rowCount;

    const { output } = await restore();

    const stringValues = columnValues({
      fake,
      tableCase: withRowIds,
      name: "stringValue",
    });
    expect(stringValues[0]).toBe("Apple");
    expect(stringValues).not.toContain("Pear");
    expect(fake.grid.sheet(valueTypesGid).rowCount).toBe(rowCountBefore);
    expect(output).toContain("row ID r:vty:pear");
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

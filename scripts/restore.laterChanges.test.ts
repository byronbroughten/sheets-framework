// The scripts project installs no configs, and valueTypesTableSheet reads them as it loads.
import "../dev/installDevConfigs.ts";

import { afterEach, describe, expect, it, vi } from "vitest";

import { valueTypesGid } from "../src/testSupport/valueTypesTableSheet.ts";
import {
  colOf,
  columnValues,
  edit,
  overwritingSend,
  reorderRows,
  topDataRowIndex,
  withRowIds,
  writeCell,
} from "./restoreFixture.ts";

afterEach(() => {
  vi.unstubAllEnvs();
});

const leaveChanged = "--leave-changed";

describe("restore when a saved cell changed since the send", () => {
  it("writes nothing and names the changed cell by its Table, column and row ID", async () => {
    const { fake, restore } = await overwritingSend(withRowIds);
    edit(fake, [
      writeCell(topDataRowIndex, colOf(withRowIds, "stringValue"), {
        stringValue: "Edited",
      }),
    ]);

    const { output, exitCode } = await restore();

    expect(exitCode).toBe(1);
    expect(output).toContain("RESTORE STOPPED, nothing written");
    expect(output).toContain("  valueTypes › String value, row ID r:vty:apple");
    expect(output).not.toContain("row ID r:vty:pear");
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Edited",
      "Overwritten",
    ]);
    expect(columnValues(fake, withRowIds, "checkbox")).toEqual([false, false]);
  });

  it("recreates no column the send deleted when it refuses", async () => {
    const { fake, restore } = await overwritingSend(withRowIds);
    const checkboxCol = colOf(withRowIds, "checkbox");
    edit(fake, [
      writeCell(topDataRowIndex, colOf(withRowIds, "stringValue"), {
        stringValue: "Edited",
      }),
      {
        deleteDimension: {
          range: {
            sheetId: valueTypesGid,
            dimension: "COLUMNS",
            startIndex: checkboxCol,
            endIndex: checkboxCol + 1,
          },
        },
      },
    ]);
    const gridBefore = fake.grid.sheet(valueTypesGid).values();

    const { output, exitCode } = await restore();

    expect(exitCode).toBe(1);
    expect(output).toContain("  valueTypes › String value, row ID r:vty:apple");
    expect(fake.grid.sheet(valueTypesGid).values()).toEqual(gridBefore);
  });

  it("with the flag, puts back every other saved cell and names the changed one as left", async () => {
    const { fake, restore } = await overwritingSend(withRowIds);
    edit(fake, [
      writeCell(topDataRowIndex, colOf(withRowIds, "stringValue"), {
        stringValue: "Edited",
      }),
    ]);

    const { output, exitCode } = await restore([leaveChanged]);

    expect(exitCode).toBeUndefined();
    expect(output).not.toContain("RESTORE STOPPED");
    expect(output).toContain("left as it is, changed since the send:");
    expect(output).toContain("  valueTypes › String value, row ID r:vty:apple");
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Edited",
      "Pear",
    ]);
    expect(columnValues(fake, withRowIds, "checkbox")).toEqual([true, true]);
  });
});

describe("restore of a saved cell the send didn't write", () => {
  it("refuses when it differs from its before value", async () => {
    const { fake, restore } = await overwritingSend(withRowIds, {
      written: { rowCount: 1 },
    });
    edit(fake, [
      writeCell(topDataRowIndex + 1, colOf(withRowIds, "stringValue"), {
        stringValue: "Plum",
      }),
    ]);

    const { output, exitCode } = await restore();

    expect(exitCode).toBe(1);
    expect(output).toContain("  valueTypes › String value, row ID r:vty:pear");
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Overwritten",
      "Plum",
    ]);
  });

  it("restores when it still holds its before value", async () => {
    const { fake, restore } = await overwritingSend(withRowIds, {
      written: { rowCount: 1 },
    });

    const { output, exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(output).not.toContain("RESTORE STOPPED");
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Apple",
      "Pear",
    ]);
  });

  it("counts a blank the send wrote as written, so the cleared cell restores", async () => {
    const { fake, restore } = await overwritingSend(withRowIds, {
      written: { text: "" },
    });

    const { output, exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(output).not.toContain("RESTORE STOPPED");
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Apple",
      "Pear",
    ]);
  });
});

describe("restore when rows it would write share a row ID", () => {
  it.each([[[]], [[leaveChanged]]])(
    "writes nothing and names the rows and the shared ID (argv %j)",
    async (argv) => {
      const { fake, restore } = await overwritingSend(withRowIds);
      edit(fake, [
        writeCell(topDataRowIndex + 1, colOf(withRowIds, "id"), {
          stringValue: "r:vty:apple",
        }),
      ]);

      const { output, exitCode } = await restore(argv);

      expect(exitCode).toBe(1);
      expect(output).toContain("RESTORE STOPPED, nothing written");
      expect(output).toContain(
        `  valueTypes: r:vty:apple on sheet rows ${topDataRowIndex + 1}, ${topDataRowIndex + 2}`,
      );
      expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
        "Overwritten",
        "Overwritten",
      ]);
    },
  );
});

describe("restore over a grid unchanged since the send", () => {
  it("restores every cell, a blank the send filled included", async () => {
    const { fake, restore } = await overwritingSend(withRowIds, {
      rows: [
        { id: "r:vty:apple", stringValue: "Apple", checkbox: true },
        { id: "r:vty:pear", checkbox: true },
      ],
    });

    const { output, exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(output).not.toContain("RESTORE STOPPED");
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Apple",
      null,
    ]);
    expect(columnValues(fake, withRowIds, "checkbox")).toEqual([true, true]);
  });

  it("restores every cell after its rows were reordered", async () => {
    const { fake, restore } = await overwritingSend(withRowIds);
    edit(fake, [reorderRows(2)]);

    const { exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Pear",
      "Apple",
    ]);
  });
});

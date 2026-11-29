// The scripts project installs no configs, and valueTypesTableSheet reads them as it loads.
import "../dev/installDevConfigs.ts";

import { afterEach, describe, expect, it, vi } from "vitest";

import { valueTypesGid } from "../src/testSupport/valueTypesTableSheet.ts";
import {
  colOf,
  columnValues,
  edit,
  overwritingSend,
  topDataRowIndex,
  withRowIds,
  writeCell,
} from "./restoreFixture.ts";

afterEach(() => {
  vi.unstubAllEnvs();
});

// A person's edit, after the send, of Apple's Text cell.
const appleEdit = writeCell(
  topDataRowIndex,
  colOf(withRowIds, "stringValue"),
  { stringValue: "Edited" },
);

describe("restore when a cell it would write changed since the send", () => {
  it("writes nothing, exits nonzero and names the cell", async () => {
    const { fake, restore } = await overwritingSend({ tableCase: withRowIds });
    edit(fake, [appleEdit]);
    const before = fake.grid.sheet(valueTypesGid).values();

    const { output, exitCode } = await restore();

    expect(exitCode).toBe(1);
    expect(output).toContain(
      [
        "RESTORE STOPPED — nothing was written. These cells changed since the send, and restoring them would overwrite the change:",
        `  Value Types › String value, row ID r:vty:apple (row ${topDataRowIndex + 1}): the send left "Overwritten", it holds "Edited" now`,
      ].join("\n"),
    );
    expect(fake.grid.sheet(valueTypesGid).values()).toEqual(before);
  });

  it("with --leave-changed, puts back every unchanged cell and leaves the changed one as it is", async () => {
    const { fake, restore } = await overwritingSend({ tableCase: withRowIds });
    edit(fake, [appleEdit]);

    const { output, exitCode } = await restore(["--leave-changed"]);

    expect(exitCode).toBeUndefined();
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Edited",
      "Pear",
    ]);
    expect(columnValues(fake, withRowIds, "checkbox")).toEqual([true, true]);
    expect(output).toContain(
      [
        "left as they are, changed since the send:",
        `  Value Types › String value, row ID r:vty:apple (row ${topDataRowIndex + 1}): the send left "Overwritten", it holds "Edited" now`,
      ].join("\n"),
    );
  });

  it("counts a cell the send wrote twice as unchanged when it holds the send's last value", async () => {
    const { fake, restore } = await overwritingSend({
      tableCase: withRowIds,
      laterFlushes: [
        [
          writeCell(topDataRowIndex, colOf(withRowIds, "stringValue"), {
            stringValue: "Rewritten",
          }),
        ],
      ],
    });
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Rewritten",
      "Overwritten",
    ]);

    const { exitCode } = await restore();

    expect(exitCode).toBeUndefined();
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Apple",
      "Pear",
    ]);
  });
});

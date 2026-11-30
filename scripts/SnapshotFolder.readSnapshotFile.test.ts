import { writeFileSync } from "node:fs";
import { join } from "node:path";

import { afterEach, describe, expect, it, vi } from "vitest";

import { snapshotsFolder } from "./snapshotFixture.ts";
import { readSnapshotFile } from "./SnapshotFolder.ts";

afterEach(() => {
  vi.unstubAllEnvs();
});

const savedColumn = {
  tabTitle: "Value Types",
  header: "Text",
  columnId: "c:vty:text",
};

// A column in the format before row-ID keys: its cells in one array from the tab's first row.
const positionalColumn = {
  ...savedColumn,
  tableId: "1234",
  values: ["c:vty:text", "", "", "Text", "Apple"],
};

// A column in the format before written values: what the send wrote to each cell isn't recorded.
const unwrittenColumn = {
  ...savedColumn,
  tableId: "1234",
  idColumnId: "c:vty:id",
  headValues: ["c:vty:text", "", "", "Text"],
  cellsByRowId: { "r:vty:apple": "Apple", "r:vty:pear": "" },
  cellsWithoutRowId: [{ sheetRow: 7, value: "Plum" }],
};

const rowIdColumn = {
  ...unwrittenColumn,
  writtenByRowId: { "r:vty:apple": "Overwritten", "r:vty:pear": "" },
};

function seededSnapshot(column: Record<string, unknown>): string {
  const name = "snapshot-seeded.json";
  const contents = {
    target: "dev",
    command: "chore overwrite",
    takenAt: "2026-11-25T12:00:00.000Z",
    plan: "",
    snapshot: { columns: [column] },
  };
  writeFileSync(join(snapshotsFolder(), name), JSON.stringify(contents));
  return name;
}

describe("readSnapshotFile", () => {
  it("refuses a file whose saved column has no tableId, naming version history as its undo", () => {
    const name = seededSnapshot(savedColumn);
    expect(() => readSnapshotFile(name)).toThrow(
      "snapshot-seeded.json predates the snapshot's Table IDs, so restore can't place its columns; the spreadsheet's version history undoes that send.",
    );
  });
  it("refuses a file that saves cells by position, naming version history as its undo", () => {
    const name = seededSnapshot(positionalColumn);
    expect(() => readSnapshotFile(name)).toThrow(
      "snapshot-seeded.json predates the row-ID snapshot, which saves each cell by its row ID, so restore can't place its cells; the spreadsheet's version history undoes that send.",
    );
  });
  it("refuses a file that doesn't record what the send wrote, naming version history as its undo", () => {
    const name = seededSnapshot(unwrittenColumn);
    expect(() => readSnapshotFile(name)).toThrow(
      "snapshot-seeded.json predates the snapshot's written values, so restore can't tell a later edit from the send's own; the spreadsheet's version history undoes that send.",
    );
  });
  it("reads back whole a file whose saved columns key their cells by row ID, with no trait records where it predates them", () => {
    const name = seededSnapshot(rowIdColumn);
    expect(readSnapshotFile(name)).toEqual({
      target: "dev",
      command: "chore overwrite",
      takenAt: "2026-11-25T12:00:00.000Z",
      plan: "",
      snapshot: { columns: [rowIdColumn], traits: [] },
    });
  });
});

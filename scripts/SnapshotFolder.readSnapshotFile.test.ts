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
  tableId: "1234",
};

function seededSnapshot(snapshot: Record<string, unknown>): string {
  const name = "snapshot-seeded.json";
  const contents = {
    target: "dev",
    command: "chore overwrite",
    takenAt: "2026-11-25T12:00:00.000Z",
    plan: "",
    snapshot,
  };
  writeFileSync(join(snapshotsFolder(), name), JSON.stringify(contents));
  return name;
}

describe("readSnapshotFile", () => {
  it("refuses a file from before cells were keyed by row ID, naming version history as its undo", () => {
    const name = seededSnapshot({
      columns: [{ ...savedColumn, values: ["Apple"] }],
      fingerprints: [],
      versionHistoryItems: [],
    });
    expect(() => readSnapshotFile(name)).toThrow(
      "snapshot-seeded.json predates the snapshot's row-ID keys, so restore can't place its cells; the spreadsheet's version history undoes that send.",
    );
  });
  it("reads a file whose saved columns each carry a tableId and their cells", () => {
    const name = seededSnapshot({
      columns: [
        {
          ...savedColumn,
          cells: [{ rowId: "r:vty:apple", before: "Apple", after: "" }],
        },
      ],
      versionHistoryItems: [],
    });
    expect(readSnapshotFile(name).command).toBe("chore overwrite");
  });
});

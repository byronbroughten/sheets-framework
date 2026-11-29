// The scripts project installs no configs, and valueTypesTableSheet reads them as it loads.
import "../dev/installDevConfigs.ts";

import { writeFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";

import { afterEach, describe, expect, it, vi } from "vitest";

import { fakeSheetsHttpTransport } from "../src/testSupport/fakeSheetsHttpTransport.ts";
import { stubSheetsService } from "../src/testSupport/fakeSheetsService.ts";
import { valueTypesTableSheet } from "../src/testSupport/valueTypesTableSheet.ts";
import { choreSheetsConfig, runRestoreOver } from "./choreFixture.ts";
import {
  bodyRows,
  columnValues,
  overwritingSend,
  withRowIds,
} from "./restoreFixture.ts";
import { readJson } from "./snapshotFixture.ts";
import type { SavedSnapshotFile } from "./SnapshotFolder.ts";

afterEach(() => {
  vi.unstubAllEnvs();
});

interface SeededSnapshot {
  name: string;
  target: string;
  takenAt: string;
  before: string;
}

// A copy of the send's snapshot file under another name, target and time, each saved cell's before value replaced, so which file a restore read shows on the grid.
function seedSnapshot(
  sentFile: string,
  { name, target, takenAt, before }: SeededSnapshot,
): void {
  const file = readJson(sentFile) as unknown as SavedSnapshotFile;
  const columns = file.snapshot.columns.map((column) => ({
    ...column,
    cells: column.cells.map((cell) => ({ ...cell, before })),
  }));
  writeFileSync(
    join(dirname(sentFile), name),
    JSON.stringify({
      ...file,
      target,
      takenAt,
      snapshot: { ...file.snapshot, columns },
    }),
  );
}

describe("restore --last", () => {
  it("restores the newest snapshot for its target, among several", async () => {
    const { fake, sheetsConfig, snapshotPath } = await overwritingSend({
      tableCase: withRowIds,
    });
    const sentFile = resolve(`${process.env.INIT_CWD}`, snapshotPath);
    const { target } = readJson(sentFile);
    seedSnapshot(sentFile, {
      name: "snapshot-older.json",
      target: `${target}`,
      takenAt: "2000-01-01T00:00:00.000Z",
      before: "Older",
    });
    seedSnapshot(sentFile, {
      name: "snapshot-other-target.json",
      target: "another-package",
      takenAt: "2999-01-01T00:00:00.000Z",
      before: "Other",
    });

    const { exitCode } = await runRestoreOver({
      sheetsConfig,
      transport: fakeSheetsHttpTransport(fake),
      argv: ["--last"],
    });

    expect(exitCode).toBeUndefined();
    expect(columnValues(fake, withRowIds, "stringValue")).toEqual([
      "Apple",
      "Pear",
    ]);
  });

  it("refuses with a clear message when its target has no snapshot", async () => {
    const fake = stubSheetsService({
      sheets: [valueTypesTableSheet(bodyRows, withRowIds)],
    });
    const sheetsConfig = choreSheetsConfig({ name: "none", source: "" });

    const { output, exitCode } = await runRestoreOver({
      sheetsConfig,
      transport: fakeSheetsHttpTransport(fake),
      argv: ["--last"],
    });

    expect(exitCode).toBe(1);
    expect(output).toMatch(
      /^restore --last: \S+ holds no snapshot of \S+'s spreadsheet\.$/m,
    );
  });
});

// The scripts project installs no configs, and syncCoordinatorTestSupport reads them as it loads.
import "../dev/installDevConfigs.ts";

import { writeFileSync } from "node:fs";
import { join } from "node:path";

import { afterEach, describe, expect, it, vi } from "vitest";

import type { PendingAlterations } from "../src/01_SpreadsheetSchema/configReaders/intendedState.ts";
import { tableLayout } from "../src/01_SpreadsheetSchema/tableLayout.ts";
import {
  bodyRowsWithNote,
  itemColumns,
  itemGid,
  itemRowId,
  noteColIndex,
  seedFixture,
} from "../src/05_Operators/syncCoordinatorTestSupport.ts";
import { fakeSheetsHttpTransport } from "../src/testSupport/fakeSheetsHttpTransport.ts";
import type { FakeSheetsService } from "../src/testSupport/fakeSheetsService.ts";
import { runRestoreOver } from "./choreFixture.ts";
import { edit } from "./restoreFixture.ts";
import { type CapturedRun, capturedRun } from "./runnerFixture.ts";
import { onlySnapshot, snapshotsFolder } from "./snapshotFixture.ts";
import type { SnapshotFileWriter } from "./SnapshotFolder.ts";
import {
  confirmedArgv,
  forceNoteHeader,
  itemWithRenamedNote,
  runSyncOver,
  syncRunner,
  syncSheetsConfig,
} from "./syncFixture.ts";

// The diff shells out to git, and a temporary package is no repo.
vi.mock("./configsDiff.ts", () => ({ readConfigsDiff: () => [] }));

afterEach(() => {
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

const headerRowIndex = tableLayout.headerZoneDepth - 1;
// bodyRowsWithNote's second row, the one holding a note.
const notedRowIndex = tableLayout.headerZoneDepth + 1;
const countColIndex = Object.keys(itemColumns).indexOf("requiredCount");
const leftSection = "left as it is, changed since the send:";
const refused = "RESTORE STOPPED, nothing written";

const noteRename: PendingAlterations = {
  tables: { item: { columns: { optionalNote: { header: "Mine" } } } },
};
const renameAndDelete: PendingAlterations = {
  tables: {
    item: {
      columns: {
        optionalNote: { header: "Mine" },
        requiredCount: { deleted: true },
      },
    },
  },
};
const noteRecord = {
  trait: "header",
  table: "Item",
  columnId: itemColumns.optionalNote.columnId,
  before: itemColumns.optionalNote.header,
  after: "Mine",
};

interface SendProps {
  alterations?: PendingAlterations;
  isHeld?: boolean;
  forced?: string[];
  fake?: FakeSheetsService;
  writeSnapshotFile?: SnapshotFileWriter;
}

interface SyncSend {
  fake: FakeSheetsService;
  before: unknown[][];
  folder: string;
  sent: CapturedRun;
  restore: (argv?: string[]) => Promise<CapturedRun>;
}

async function syncSend({
  alterations = noteRename,
  isHeld = false,
  forced = [],
  fake = seedFixture({ item: { bodyRows: bodyRowsWithNote } }),
  writeSnapshotFile,
}: SendProps = {}): Promise<SyncSend> {
  const folder = snapshotsFolder();
  const before = itemGrid(fake);
  const sheetsConfig = syncSheetsConfig(alterations);
  const transport = fakeSheetsHttpTransport(fake);
  const argv = isHeld
    ? await confirmedArgv({ sheetsConfig, transport }, forced)
    : ["--send", ...forced];
  const sent = await runSyncOver({
    sheetsConfig,
    transport,
    argv: [...argv, "--snapshots", folder, "--restore-script", "app:restore"],
    writeSnapshotFile,
  });
  return {
    fake,
    before,
    folder,
    sent,
    restore: (restoreArgv = []) =>
      runRestoreOver({
        sheetsConfig,
        transport,
        argv: [onlySnapshot(folder).name, ...restoreArgv],
      }),
  };
}

// A count the deletion of its column would lose.
function itemWithCount(): FakeSheetsService {
  return seedFixture({
    item: { bodyRows: [{ id: itemRowId, requiredCount: 42 }] },
  });
}

// A held overwrite of the note column's cells beside the count column's header.
function overwriteAndRename(): Promise<SyncSend> {
  return syncSend({
    isHeld: true,
    alterations: {
      tables: {
        item: {
          columns: {
            optionalNote: { formula: '="computed"' },
            requiredCount: { header: "Tally" },
          },
        },
      },
    },
  });
}

function itemGrid(fake: FakeSheetsService): unknown[][] {
  return structuredClone(fake.grid.sheet(itemGid).values());
}

function headerOf(fake: FakeSheetsService, colIndex: number): unknown {
  return itemGrid(fake)[headerRowIndex]?.[colIndex];
}

interface ItemCell {
  rowIndex: number;
  colIndex: number;
}

// A person's edit of one Item cell.
function type(
  fake: FakeSheetsService,
  { rowIndex, colIndex }: ItemCell,
  text: string,
): void {
  edit(fake, [
    {
      updateCells: {
        range: {
          sheetId: itemGid,
          startRowIndex: rowIndex,
          endRowIndex: rowIndex + 1,
          startColumnIndex: colIndex,
          endColumnIndex: colIndex + 1,
        },
        rows: [{ values: [{ userEnteredValue: { stringValue: text } }] }],
        fields: "userEnteredValue",
      },
    },
  ]);
}

function savedTraits(folder: string): unknown {
  const { snapshot } = onlySnapshot(folder).file;
  return (snapshot as { traits?: unknown }).traits;
}

describe("restore of a sync send's header change", () => {
  it("puts back the header the snapshot file recorded", async () => {
    const { fake, before, folder, restore } = await syncSend();
    expect(headerOf(fake, noteColIndex)).toBe("Mine");
    expect(savedTraits(folder)).toEqual([
      {
        ...noteRecord,
        sheetGid: itemGid,
        tabTitle: "Item",
        tableId: "item",
        header: noteRecord.before,
        columnIdRowIndex: 0,
      },
    ]);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(itemGrid(fake)).toEqual(before);
    expect(output).toContain(
      `restored:\n  Item › ${noteRecord.before}, header`,
    );
  });

  it("finds the column by its column ID where it moved since the send", async () => {
    const { fake, restore } = await syncSend();
    edit(fake, [
      {
        insertDimension: {
          range: {
            sheetId: itemGid,
            dimension: "COLUMNS",
            startIndex: 0,
            endIndex: 1,
          },
        },
      },
    ]);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(headerOf(fake, noteColIndex + 1)).toBe(noteRecord.before);
  });

  it("writes nothing over a header already back as it was", async () => {
    const { fake, before, restore } = await syncSend();
    type(
      fake,
      { rowIndex: headerRowIndex, colIndex: noteColIndex },
      noteRecord.before,
    );

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(itemGrid(fake)).toEqual(before);
    expect(output).not.toContain(", header");
  });

  it("lists a header whose column is gone as not restored", async () => {
    const { fake, restore } = await syncSend();
    edit(fake, [
      {
        deleteDimension: {
          range: {
            sheetId: itemGid,
            dimension: "COLUMNS",
            startIndex: noteColIndex,
            endIndex: noteColIndex + 1,
          },
        },
      },
    ]);
    const left = itemGrid(fake);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(itemGrid(fake)).toEqual(left);
    expect(output).toContain(
      `not restored, its tab, Table or column is gone:\n  Item › ${noteRecord.before}, header`,
    );
  });

  it("restores a snapshot file written before it held trait records", async () => {
    const { fake, folder, before, restore } = await overwriteAndRename();
    const { name, file } = onlySnapshot(folder);
    const snapshot = { ...(file.snapshot as object), traits: undefined };
    writeFileSync(join(folder, name), JSON.stringify({ ...file, snapshot }));
    expect(savedTraits(folder)).toBeUndefined();

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(itemGrid(fake)[notedRowIndex]).toEqual(before[notedRowIndex]);
    expect(headerOf(fake, countColIndex)).toBe("Tally");
  });
});

describe("restore when a header changed since the send", () => {
  it("writes nothing, naming the header and a changed cell in one refusal", async () => {
    const { fake, restore } = await overwriteAndRename();
    type(fake, { rowIndex: headerRowIndex, colIndex: countColIndex }, "Later");
    type(fake, { rowIndex: notedRowIndex, colIndex: noteColIndex }, "typed");
    const left = itemGrid(fake);

    const { output, exitCode } = await restore();

    expect(exitCode).toBe(1);
    expect(output).toContain(refused);
    expect(output).toContain(
      `Item › ${itemColumns.requiredCount.header}, header`,
    );
    expect(output).toContain(
      `Item › ${itemColumns.optionalNote.header}, row ID r:itm:second`,
    );
    expect(itemGrid(fake)).toEqual(left);
  });

  it("refuses over the header alone", async () => {
    const { fake, restore } = await syncSend();
    type(fake, { rowIndex: headerRowIndex, colIndex: noteColIndex }, "Later");

    const { output, exitCode } = await restore();

    expect(exitCode).toBe(1);
    expect(output).toContain(refused);
    expect(output).toContain(`Item › ${noteRecord.before}, header`);
    expect(headerOf(fake, noteColIndex)).toBe("Later");
  });

  it("leaves and names it with --leave-changed, restoring the cells and the other headers", async () => {
    const { fake, before, restore } = await syncSend({
      isHeld: true,
      alterations: {
        tables: {
          item: {
            columns: {
              optionalNote: { header: "Mine", formula: '="computed"' },
              requiredCount: { header: "Tally" },
            },
          },
        },
      },
    });
    type(fake, { rowIndex: headerRowIndex, colIndex: countColIndex }, "Later");

    const { output, exitCode } = await restore(["--leave-changed"]);

    expect(exitCode, output).toBeUndefined();
    expect(headerOf(fake, countColIndex)).toBe("Later");
    expect(headerOf(fake, noteColIndex)).toBe(noteRecord.before);
    expect(itemGrid(fake)[notedRowIndex]).toEqual(before[notedRowIndex]);
    expect(output).toContain(
      `${leftSection}\n  Item › ${itemColumns.requiredCount.header}, header`,
    );
  });

  it("puts a header back beside a column the send deleted", async () => {
    const { fake, restore } = await syncSend({
      isHeld: true,
      alterations: renameAndDelete,
      fake: itemWithCount(),
    });

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(headerOf(fake, noteColIndex)).toBe(noteRecord.before);
    expect(headerOf(fake, countColIndex)).toBe(
      itemColumns.requiredCount.header,
    );
  });
});

describe("a sync send's trait records", () => {
  it("are in the file of a send stopped partway", async () => {
    let writeCount = 0;
    const { fake, folder, sent, restore } = await syncSend({
      isHeld: true,
      alterations: renameAndDelete,
      fake: itemWithCount(),
      writeSnapshotFile: (path, text) => {
        writeCount += 1;
        if (writeCount === 2) throw new Error("disk full");
        writeFileSync(path, text);
      },
    });
    expect(sent.output).toContain("STOPPED PARTWAY: flush 1 landed");
    expect(savedTraits(folder)).toMatchObject([noteRecord]);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(headerOf(fake, noteColIndex)).toBe(noteRecord.before);
  });

  it("are in the file whose rewrite at the send's end fails", async () => {
    const { fake, folder, sent, restore } = await syncSend({
      isHeld: true,
      alterations: renameAndDelete,
      fake: itemWithCount(),
      // Only the report the run prints names the deletion this way.
      writeSnapshotFile: (path, text) => {
        if (text.includes("delete the column")) throw new Error("disk full");
        writeFileSync(path, text);
      },
    });
    expect(sent.output).toContain("so it lacks the run's plan: disk full");
    expect(savedTraits(folder)).toMatchObject([noteRecord]);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(headerOf(fake, noteColIndex)).toBe(noteRecord.before);
  });

  it("are in the file of a send that throws", async () => {
    const folder = snapshotsFolder();
    const answer = fakeSheetsHttpTransport(
      seedFixture({ item: { bodyRows: bodyRowsWithNote } }),
    );
    const runner = syncRunner({
      sheetsConfig: syncSheetsConfig(noteRename),
      transport: (request) => {
        if (request.url.includes(":batchUpdate")) throw new Error("quota");
        return answer(request);
      },
      argv: ["--send", "--snapshots", folder],
    });

    await capturedRun(() => expect(runner.run()).rejects.toThrow("quota"));

    expect(savedTraits(folder)).toMatchObject([noteRecord]);
  });

  it("leave out a forced header, which only version history undoes", async () => {
    const { folder } = await syncSend({
      forced: forceNoteHeader,
      fake: itemWithRenamedNote([{ id: itemRowId, requiredCount: 1 }]),
    });

    expect(savedTraits(folder)).toEqual([]);
  });
});

// The scripts project installs no configs, and syncCoordinatorTestSupport reads them as it loads.
import "../dev/installDevConfigs.ts";

import {
  existsSync,
  mkdirSync,
  readdirSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { join } from "node:path";

import { afterEach, describe, expect, it, vi } from "vitest";

import type { SheetsHttpTransport } from "../src/00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type { PendingAlterations } from "../src/01_SpreadsheetSchema/configReaders/intendedState.ts";
import {
  bodyRowsWithNote,
  itemColumns,
  itemRowId,
  seedFixture,
} from "../src/05_Operators/syncCoordinatorTestSupport.ts";
import type { SendSnapshot } from "../src/nodeHost/SendSnapshotTaker.ts";
import { fakeSheetsHttpTransport } from "../src/testSupport/fakeSheetsHttpTransport.ts";
import type { FakeSheetsService } from "../src/testSupport/fakeSheetsService.ts";
import { heldMarks } from "../src/testSupport/heldMarks.ts";
import { capturedRun } from "./runnerFixture.ts";
import {
  clock,
  onlySnapshot,
  seedAgedFiles,
  snapshotFiles,
  snapshotsFolder,
} from "./snapshotFixture.ts";
import {
  confirmedArgv,
  forceNoteHeader,
  itemValues,
  itemWithRenamedNote,
  runSyncOver,
  syncRunner,
  type SyncRunProps,
  syncSheetsConfig,
} from "./syncFixture.ts";

// The diff shells out to git, and a temporary package is no repo.
vi.mock("./configsDiff.ts", () => ({ readConfigsDiff: () => [] }));

afterEach(() => {
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

const noteDeletion: PendingAlterations = {
  tables: { item: { columns: { optionalNote: { isDeleted: true } } } },
};
const noteRename: PendingAlterations = {
  tables: { item: { columns: { optionalNote: { header: "Mine" } } } },
};
// The forced header's trait record, by the live header it sent over.
const forcedHeaderBefore = '"before":"Theirs"';
function itemWithNote(): FakeSheetsService {
  return seedFixture({ item: { bodyRows: bodyRowsWithNote } });
}

function namedFolderArgs(folder: string): string[] {
  return ["--snapshots", folder, "--restore-script", "app:restore"];
}

// Throws each failure on its matching requests once a flush has gone out, and answers every other one.
function failingAfterSend(
  answer: SheetsHttpTransport,
  failures: Record<string, string>,
): SheetsHttpTransport {
  let hasSent = false;
  return (request) => {
    for (const [urlPart, message] of Object.entries(failures)) {
      if (hasSent && request.url.includes(urlPart)) throw new Error(message);
    }
    if (request.url.includes(":batchUpdate")) hasSent = true;
    return answer(request);
  };
}

describe("a sync's confirmed send's snapshot file", () => {
  it("lands in the folder the caller names, with the printed plan, before the undo line naming the caller's restore", async () => {
    const folder = snapshotsFolder();
    const fake = itemWithNote();
    const props = {
      sheetsConfig: syncSheetsConfig(noteDeletion),
      transport: fakeSheetsHttpTransport(fake),
    };
    const argv = await confirmedArgv(props);

    const { output, exitCode } = await runSyncOver({
      ...props,
      argv: [...argv, ...namedFolderArgs(folder)],
    });

    expect(exitCode).toBe(0);
    const { name, file } = onlySnapshot(folder);
    expect(file).toMatchObject({
      command: "sync",
      target: expect.stringContaining("sync-send-"),
      takenAt: clock.toISOString(),
    });
    expect(JSON.stringify(file.snapshot)).toContain("kept");
    const plan = `${file.plan}`;
    expect(plan).toContain(
      "item › optionalNote › isDeleted: delete the column",
    );
    expect(output).toContain(plan);
    expect(
      output.indexOf(`undo: npm run app:restore -- ${name} (kept 30 days)`),
    ).toBeGreaterThan(output.indexOf(plan));
    expect(itemValues(fake)).not.toContain("kept");
  });

  it("keys rows whose blank IDs the send fills by those IDs, when a Table rename, a tab trait and a new column go out ahead of the fill", async () => {
    const folder = snapshotsFolder();
    const fake = seedFixture({
      item: {
        name: "item",
        bodyRows: [
          { id: itemRowId },
          { optionalNote: "kept" },
          { optionalNote: "kept too" },
        ],
      },
    });
    const props = {
      sheetsConfig: syncSheetsConfig({
        tables: {
          item: {
            name: "thing",
            columns: { optionalNote: { formula: '="computed"' } },
            newColumns: [{ columns: [{ header: "Extra" }] }],
          },
        },
        tabs: { item: { color: "#ff0000", frozenRows: 1 } },
      }),
      transport: fakeSheetsHttpTransport(fake),
    };
    const argv = await confirmedArgv(props);

    await runSyncOver({
      ...props,
      argv: [...argv, ...namedFolderArgs(folder)],
    });

    const { columns } = onlySnapshot(folder).file.snapshot as SendSnapshot;
    const noteColumn = columns.find(
      ({ columnId }) => columnId === itemColumns.optionalNote.columnId,
    );
    expect(noteColumn?.cellsWithoutRowId).toEqual([]);
    expect(Object.values(noteColumn?.cellsByRowId ?? {})).toEqual([
      "",
      "kept",
      "kept too",
    ]);
    expect(itemValues(fake)).toEqual(
      expect.arrayContaining(Object.keys(noteColumn?.cellsByRowId ?? {})),
    );
  });

  it("is not written by a dry run, which prints no undo line", async () => {
    const folder = snapshotsFolder();
    const fake = itemWithNote();

    const { output } = await runSyncOver({
      sheetsConfig: syncSheetsConfig(noteDeletion),
      transport: fakeSheetsHttpTransport(fake),
      argv: namedFolderArgs(folder),
    });

    expect(snapshotFiles(folder)).toEqual([]);
    expect(output).not.toContain("undo:");
    expect(itemValues(fake)).toContain("kept");
  });

  it("is not written for a send stopped before any flush landed", async () => {
    const folder = snapshotsFolder();
    const fake = itemWithNote();
    const answer = fakeSheetsHttpTransport(fake);
    const props = {
      sheetsConfig: syncSheetsConfig(noteDeletion),
      transport: answer,
    };
    const argv = await confirmedArgv(props);

    const { output } = await runSyncOver({
      ...props,
      transport: (request) => {
        if (request.url.includes(":batchUpdate")) {
          throw new Error(
            "Invalid requests[0].deleteRange: You cannot insert or delete cells over part of a table.",
          );
        }
        return answer(request);
      },
      argv: [...argv, ...namedFolderArgs(folder)],
    });

    expect(output).toContain("before any flush landed");
    expect(snapshotFiles(folder)).toEqual([]);
    expect(output).not.toContain("undo:");
  });
});

describe("a sync's forced send's snapshot file", () => {
  it("is written without --confirm, recording the forced trait for restore rather than leaving it to version history", async () => {
    const folder = snapshotsFolder();
    const fake = itemWithRenamedNote();

    const { output } = await runSyncOver({
      sheetsConfig: syncSheetsConfig(noteRename),
      transport: fakeSheetsHttpTransport(fake),
      argv: ["--send", ...forceNoteHeader, ...namedFolderArgs(folder)],
    });

    const { name, file } = onlySnapshot(folder);
    expect(output).toContain(`${file.plan}`);
    const afterUndo = output.slice(
      output.indexOf(`undo: npm run app:restore -- ${name}`),
    );
    expect(afterUndo).not.toContain(
      "undone only by the spreadsheet's version history:",
    );
    expect(output).toContain(
      ["sent over the live value by --force", `  ${heldMarks.restorable}`].join(
        "\n",
      ),
    );
    expect(output).not.toContain("unrestorable");
    expect(JSON.stringify(file.snapshot)).toContain(forcedHeaderBefore);
    expect(file).toMatchObject({ snapshot: { versionHistoryItems: [] } });
    expect(itemValues(fake)).toContain("Mine");
  });

  it("is written, with the undo line, for a send a held flush stopped partway", async () => {
    const folder = snapshotsFolder();
    const sheetsConfig = syncSheetsConfig({
      tables: {
        item: {
          columns: {
            optionalNote: { header: "Mine" },
            requiredCount: { isDeleted: true },
          },
        },
      },
    });
    const argv = await confirmedArgv(
      {
        sheetsConfig,
        transport: fakeSheetsHttpTransport(itemWithRenamedNote()),
      },
      forceNoteHeader,
    );
    // A row a person added after the dry run, which the token doesn't cover.
    const changed = itemWithRenamedNote([
      { id: itemRowId, requiredCount: 1 },
      { id: "r:itm:second", requiredCount: 2 },
    ]);

    const { output, exitCode } = await runSyncOver({
      sheetsConfig,
      transport: fakeSheetsHttpTransport(changed),
      argv: [...argv, ...namedFolderArgs(folder)],
    });

    expect(exitCode).toBe(1);
    expect(output).toContain("STOPPED PARTWAY");
    const { name, file } = onlySnapshot(folder);
    expect(file.plan).toContain("STOPPED PARTWAY");
    expect(output).toContain(`undo: npm run app:restore -- ${name}`);
    expect(itemValues(changed)).toContain("Mine");
    expect(itemValues(changed)).toContain(2);
  });
});

describe("a sync's held send that throws", () => {
  it("still writes the snapshot, with the requests as its plan, and prints the undo line", async () => {
    const folder = snapshotsFolder();
    const fake = itemWithNote();
    const answer = fakeSheetsHttpTransport(fake);
    const props = {
      sheetsConfig: syncSheetsConfig(noteDeletion),
      transport: answer,
    };
    const argv = await confirmedArgv(props);
    const runner = syncRunner({
      ...props,
      transport: failingAfterSend(answer, {
        ":getByDataFilter": "The read after the send failed.",
      }),
      argv: [...argv, ...namedFolderArgs(folder)],
    });

    const { output } = await capturedRun(() =>
      expect(runner.run()).rejects.toThrow("The read after the send failed."),
    );

    const { name, file } = onlySnapshot(folder);
    expect(file.plan).toContain("delete 1 columns");
    expect(output).toContain(`${file.plan}`);
    expect(output).toContain(`undo: npm run app:restore -- ${name}`);
  });
});

// A file where the snapshots folder goes, so writing a snapshot there throws.
function unwritableFolder(folder: string): string {
  const path = join(folder, "taken");
  writeFileSync(path, "");
  return path;
}

describe("a sync's held send whose snapshot or generated files fail", () => {
  it("is stopped before its first flush, with nothing sent and no generated file written, when its snapshot can't be written", async () => {
    const folder = snapshotsFolder();
    const sheetsConfig = syncSheetsConfig(noteDeletion);
    const fake = itemWithNote();
    const answer = fakeSheetsHttpTransport(fake);
    const argv = await confirmedArgv({ sheetsConfig, transport: answer });
    // The dry run wrote it too, so only the send can put it back.
    const tableConfigs = join(sheetsConfig.generatedDir, "tableConfigs.ts");
    rmSync(tableConfigs);

    const { output, exitCode } = await runSyncOver({
      sheetsConfig,
      transport: answer,
      argv: [...argv, ...namedFolderArgs(unwritableFolder(folder))],
    });

    expect(exitCode).toBe(1);
    expect(output).toContain(
      "STOPPED: the send was stopped before any flush landed, because its snapshot file couldn't be written",
    );
    expect(output).toContain("Nothing was sent.");
    expect(itemValues(fake)).toContain("kept");
    expect(existsSync(tableConfigs)).toBe(false);
    expect(output).not.toContain("undo:");
  });

  it("says the file lacks the run's plan when only its rewrite at the send's end fails, still prints the undo line and writes the generated files, and exits 1", async () => {
    const folder = snapshotsFolder();
    const sheetsConfig = syncSheetsConfig(noteDeletion);
    const fake = itemWithNote();
    const answer = fakeSheetsHttpTransport(fake);
    const argv = await confirmedArgv({ sheetsConfig, transport: answer });
    const tableConfigs = join(sheetsConfig.generatedDir, "tableConfigs.ts");
    rmSync(tableConfigs);

    const { output, exitCode } = await runSyncOver({
      sheetsConfig,
      transport: answer,
      argv: [...argv, ...namedFolderArgs(folder)],
      // Only the report the run prints names the deletion this way.
      writeSnapshotFile: ({ path, text }) => {
        if (text.includes("delete the column")) throw new Error("disk full");
        writeFileSync(path, text);
      },
    });

    expect(exitCode).toBe(1);
    expect(output).toContain(
      "sync: the snapshot file couldn't be rewritten once the send ended, so it lacks the run's plan: disk full",
    );
    const { name, file } = onlySnapshot(folder);
    expect(output).toContain(`undo: npm run app:restore -- ${name}`);
    expect(JSON.stringify(file.snapshot)).toContain("kept");
    expect(existsSync(tableConfigs)).toBe(true);
    expect(itemValues(fake)).not.toContain("kept");
    expect(readdirSync(folder)).toEqual([name]);
  });

  it("still prints the undo line when a generated file can't be written", async () => {
    const folder = snapshotsFolder();
    const sheetsConfig = syncSheetsConfig(noteDeletion);
    const transport = fakeSheetsHttpTransport(itemWithNote());
    const argv = await confirmedArgv({ sheetsConfig, transport });
    // A folder where the file goes, so writing it throws.
    const tableConfigs = join(sheetsConfig.generatedDir, "tableConfigs.ts");
    rmSync(tableConfigs);
    mkdirSync(tableConfigs);
    const runner = syncRunner({
      sheetsConfig,
      transport,
      argv: [...argv, ...namedFolderArgs(folder)],
    });

    const { output } = await capturedRun(() =>
      expect(runner.run()).rejects.toThrow("EISDIR"),
    );

    const { name } = onlySnapshot(folder);
    expect(output).toContain(`undo: npm run app:restore -- ${name}`);
  });
});

describe("a sync's send with nothing held", () => {
  it("writes its snapshot file, with the printed plan, before the undo line naming the window", async () => {
    const folder = snapshotsFolder();
    const fake = itemWithNote();

    const { output, exitCode } = await runSyncOver({
      sheetsConfig: syncSheetsConfig(noteRename),
      transport: fakeSheetsHttpTransport(fake),
      argv: ["--send", ...namedFolderArgs(folder)],
    });

    expect(exitCode, output).toBe(0);
    const { name, file } = onlySnapshot(folder);
    expect(file).toMatchObject({
      command: "sync",
      takenAt: clock.toISOString(),
    });
    const plan = `${file.plan}`;
    expect(output).toContain(plan);
    const undo = `undo: npm run app:restore -- ${name} (kept 30 days)`;
    expect(output.indexOf(undo)).toBeGreaterThan(output.indexOf(plan));
    expect(itemValues(fake)).toContain("Mine");
  });

  it("writes none, and prints no undo line, when it sends no flush", async () => {
    const folder = snapshotsFolder();

    const { output } = await runSyncOver({
      sheetsConfig: syncSheetsConfig({}),
      transport: fakeSheetsHttpTransport(itemWithNote()),
      argv: ["--send", ...namedFolderArgs(folder)],
    });

    expect(snapshotFiles(folder)).toEqual([]);
    expect(output).not.toContain("undo:");
  });

  it("is stopped before its first flush, with nothing sent, when its snapshot can't be written", async () => {
    const folder = snapshotsFolder();
    const fake = itemWithNote();

    const { output, exitCode } = await runSyncOver({
      sheetsConfig: syncSheetsConfig(noteRename),
      transport: fakeSheetsHttpTransport(fake),
      argv: ["--send", ...namedFolderArgs(unwritableFolder(folder))],
    });

    expect(exitCode).toBe(1);
    expect(output).toContain(
      "STOPPED: the send was stopped before any flush landed, because its snapshot file couldn't be written",
    );
    expect(itemValues(fake)).not.toContain("Mine");
    expect(output).not.toContain("undo:");
  });
});

// The count the column deletion saves, which no other cell holds.
const deletedCount = 42;

// Two covered flushes: the forced header rename, then the deletion of the count column.
async function twoFlushSend(): Promise<{
  fake: FakeSheetsService;
  props: Omit<SyncRunProps, "argv">;
  argv: string[];
}> {
  const sheetsConfig = syncSheetsConfig({
    tables: {
      item: {
        columns: {
          optionalNote: { header: "Mine" },
          requiredCount: { isDeleted: true },
        },
      },
    },
  });
  const fake = itemWithRenamedNote([
    { id: itemRowId, requiredCount: deletedCount },
  ]);
  const props = { sheetsConfig, transport: fakeSheetsHttpTransport(fake) };
  const argv = await confirmedArgv(props, forceNoteHeader);
  return { fake, props, argv };
}

interface SnapshotWrite {
  snapshot: string;
  grid: unknown[];
}

describe("a sync's send of several flushes", () => {
  it("has each flush's saved cells on disk before the flush changes the grid, and leaves no partial file", async () => {
    const folder = snapshotsFolder();
    const { fake, props, argv } = await twoFlushSend();
    const writes: SnapshotWrite[] = [];

    const { output, exitCode } = await runSyncOver({
      ...props,
      argv: [...argv, ...namedFolderArgs(folder)],
      writeSnapshotFile: ({ path, text }) => {
        writes.push({
          snapshot: JSON.stringify(JSON.parse(text).snapshot),
          grid: itemValues(fake),
        });
        writeFileSync(path, text);
      },
    });

    expect(exitCode, output).toBe(0);
    expect(writes.length).toBeGreaterThan(2);
    const [first, second] = writes;
    expect(first?.snapshot).toContain(forcedHeaderBefore);
    expect(first?.grid).toContain("Theirs");
    expect(first?.snapshot).not.toContain(`:${deletedCount}`);
    expect(second?.snapshot).toContain(forcedHeaderBefore);
    expect(second?.snapshot).toContain(`:${deletedCount}`);
    expect(second?.grid).toContain(deletedCount);
    expect(itemValues(fake)).not.toContain(deletedCount);
    const { name } = onlySnapshot(folder);
    expect(readdirSync(folder)).toEqual([name]);
  });

  it("is stopped before the flush whose snapshot can't be written, with the earlier flushes landed and the file holding them", async () => {
    const folder = snapshotsFolder();
    const { fake, props, argv } = await twoFlushSend();
    let writeCount = 0;

    const { output, exitCode } = await runSyncOver({
      ...props,
      argv: [...argv, ...namedFolderArgs(folder)],
      writeSnapshotFile: ({ path, text }) => {
        writeCount += 1;
        if (writeCount === 2) throw new Error("disk full");
        writeFileSync(path, text);
      },
    });

    expect(exitCode).toBe(1);
    expect(output).toContain(
      "STOPPED PARTWAY: flush 1 landed; flush 2 was stopped, because its snapshot file couldn't be written: disk full.",
    );
    const { name, file } = onlySnapshot(folder);
    expect(output).toContain(`undo: npm run app:restore -- ${name}`);
    expect(JSON.stringify(file.snapshot)).toContain(forcedHeaderBefore);
    expect(itemValues(fake)).toContain("Mine");
    expect(itemValues(fake)).toContain(deletedCount);
    expect(readdirSync(folder)).toEqual([name]);
  });
});

describe("a sync's held send prunes its snapshot folder", () => {
  it("removes snapshots older than 30 days by their file time and keeps newer ones and other files", async () => {
    const folder = snapshotsFolder();
    const seeded = seedAgedFiles(folder);
    const props = {
      sheetsConfig: syncSheetsConfig(noteDeletion),
      transport: fakeSheetsHttpTransport(itemWithNote()),
    };
    const argv = await confirmedArgv(props);

    await runSyncOver({ ...props, argv: [...argv, "--snapshots", folder] });

    expect(existsSync(seeded.old)).toBe(false);
    expect(existsSync(seeded.recent)).toBe(true);
    expect(existsSync(seeded.other)).toBe(true);
    expect(snapshotFiles(folder)).toHaveLength(2);
  });
});

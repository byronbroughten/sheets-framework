import { existsSync, writeFileSync } from "node:fs";
import { join } from "node:path";

import { afterEach, describe, expect, it, vi } from "vitest";

import {
  choreSheetsConfig,
  emptySheetsTransport,
  replaceRentSheetsConfig,
  runChoreOver,
  srcModule,
} from "./choreFixture.ts";
import { tokenOf } from "./runnerFixture.ts";
import {
  clock,
  onlySnapshot,
  seedAgedFiles,
  snapshotFiles,
  snapshotsFolder,
} from "./snapshotFixture.ts";

afterEach(() => {
  vi.unstubAllEnvs();
});

// Runs replaceRent as a dry run, then as the send its token covers.
async function confirmedSend(sheetsConfig = replaceRentSheetsConfig()) {
  function run(argv: string[]) {
    return runChoreOver({
      sheetsConfig,
      transport: emptySheetsTransport(),
      argv: ["replaceRent", ...argv],
      now: () => clock,
    });
  }
  const dryRun = await run([]);
  const token = tokenOf(dryRun.output);
  function sent(extra: string[]) {
    return run(["--send", "--confirm", `${token}`, ...extra]);
  }
  return { dryRun, sent, sheetsConfig };
}

describe("a chore's confirmed send's snapshot file", () => {
  it("lands in the folder the caller names, with the plan, and the undo line names the restore the caller names", async () => {
    const folder = snapshotsFolder();
    const { sent } = await confirmedSend();

    const { output } = await sent([
      "--snapshots",
      folder,
      "--restore-script",
      "app:restore",
    ]);

    const { name, file } = onlySnapshot(folder);
    expect(output).toContain(
      `undo: npm run app:restore -- ${name} (kept 30 days)`,
    );
    expect(file).toMatchObject({
      command: "chore replaceRent",
      takenAt: clock.toISOString(),
      snapshot: { columns: [] },
    });
    const plan = `${file.plan}`;
    expect(plan).toContain("findReplace");
    expect(output).toContain(plan);
  });

  it("marks the held items the snapshot can't cover unrestorable in the send's report, and doesn't name them again beside the undo line", async () => {
    const folder = snapshotsFolder();
    const { sent } = await confirmedSend();

    const { output } = await sent(["--snapshots", folder]);

    const findReplace =
      'a find-and-replace of "Rent" with "Lease", which can reach entered data anywhere';
    expect(output).toContain(
      [
        findReplace,
        "  unrestorable: restore can't undo it, so only --confirm sends it",
      ].join("\n"),
    );
    const afterUndo = output.slice(output.indexOf("undo: "));
    expect(afterUndo).not.toContain(findReplace);
    expect(afterUndo).not.toContain("undone only by");
  });

  it("falls back to the package's .probe/snapshots and its own restore script", async () => {
    const { sent, sheetsConfig } = await confirmedSend();
    vi.stubEnv("INIT_CWD", sheetsConfig.dir);

    const { output } = await sent([]);

    const folder = join(sheetsConfig.dir, ".probe", "snapshots");
    const [name] = snapshotFiles(folder);
    expect(snapshotFiles(folder)).toHaveLength(1);
    expect(output).toContain(
      `undo: npm run restore -- ${join(".probe", "snapshots", `${name}`)}`,
    );
  });

  it("stops the send before its first flush, sending nothing, when it can't be written", async () => {
    const folder = snapshotsFolder();
    // A file where the snapshots folder goes, so writing a snapshot there throws.
    const taken = join(folder, "taken");
    writeFileSync(taken, "");
    const { sent } = await confirmedSend();

    const { output, exitCode } = await sent(["--snapshots", taken]);

    expect(exitCode).toBe(1);
    expect(output).toContain(
      "STOPPED: the send was stopped before any flush landed, because its snapshot file couldn't be written",
    );
    expect(output).not.toContain("SENT");
    expect(output).not.toContain("undo:");
  });

  it("is not written by a dry run, which prints no undo line", async () => {
    const folder = snapshotsFolder();
    const sheetsConfig = replaceRentSheetsConfig();

    const dryRun = await runChoreOver({
      sheetsConfig,
      transport: emptySheetsTransport(),
      argv: ["replaceRent", "--snapshots", folder, "--restore-script", "x"],
      now: () => clock,
    });

    expect(snapshotFiles(folder)).toEqual([]);
    expect(dryRun.output).not.toContain("undo:");
  });
});

// A chore whose one flush adds a tab, which the gate lets through.
const addTabChoreSource = `
import { googleRawRequest } from ${srcModule("00_Source/GoogleSheets/GoogleSheetsAPI.ts")};
import { SpreadsheetRaw } from ${srcModule("02_SpreadsheetRaw/SpreadsheetRaw.ts")};

export const addTab = {
  description: "adds a Notes tab",
  action() {
    SpreadsheetRaw.init()
      .gatherRawOperation(
        googleRawRequest({ addSheet: { properties: { title: "Notes" } } }),
      )
      .batchUpdateGSheets();
  },
};
`;

// A chore that sends no flush.
const idleChoreSource = `
export const idle = {
  description: "does nothing",
  action() {},
};
`;

function unheldSend(name: string, source: string, folder: string) {
  return runChoreOver({
    sheetsConfig: choreSheetsConfig({ name, source }),
    transport: emptySheetsTransport(),
    argv: [name, "--send", "--snapshots", folder],
    now: () => clock,
  });
}

describe("a chore's send with nothing held", () => {
  it("writes its snapshot file, with no saved column, and prints the undo line naming the window", async () => {
    const folder = snapshotsFolder();

    const { output } = await unheldSend("addTab", addTabChoreSource, folder);

    expect(output).not.toContain("STOPPED");
    const { name, file } = onlySnapshot(folder);
    expect(file).toMatchObject({
      command: "chore addTab",
      takenAt: clock.toISOString(),
      snapshot: { columns: [], versionHistoryItems: [] },
    });
    expect(output).toContain(`undo: npm run restore -- ${name} (kept 30 days)`);
  });

  it("writes none, and prints no undo line, when it sends no flush", async () => {
    const folder = snapshotsFolder();

    const { output } = await unheldSend("idle", idleChoreSource, folder);

    expect(snapshotFiles(folder)).toEqual([]);
    expect(output).not.toContain("undo:");
  });
});

describe("a chore's confirmed send prunes its snapshot folder", () => {
  it("removes snapshots older than 30 days by their file time and keeps newer ones and other files", async () => {
    const folder = snapshotsFolder();
    const seeded = seedAgedFiles(folder);
    const { sent } = await confirmedSend();

    await sent(["--snapshots", folder]);

    expect(existsSync(seeded.old)).toBe(false);
    expect(existsSync(seeded.recent)).toBe(true);
    expect(existsSync(seeded.other)).toBe(true);
    expect(snapshotFiles(folder)).toHaveLength(2);
  });
});

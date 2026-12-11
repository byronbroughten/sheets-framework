// The scripts project installs no configs, and syncCoordinatorTestSupport reads them as it loads.
import "../dev/installDevConfigs.ts";

import { join } from "node:path";

import { afterEach, describe, expect, it, vi } from "vitest";

import type { PendingAlterations } from "../src/01_SpreadsheetSchema/configReaders/intendedState.ts";
import {
  itemRowId,
  seedFixture,
} from "../src/05_Operators/syncCoordinatorTestSupport.ts";
import { fakeSheetsHttpTransport } from "../src/testSupport/fakeSheetsHttpTransport.ts";
import type { FakeSheetsService } from "../src/testSupport/fakeSheetsService.ts";
import { tokenOf } from "./runnerFixture.ts";
import { readJson, snapshotFiles, snapshotsFolder } from "./snapshotFixture.ts";
import {
  confirmedArgv,
  forceNoteHeader,
  itemValues,
  itemWithRenamedNote,
  runSyncOver,
  syncSheetsConfig,
} from "./syncFixture.ts";

// The diff shells out to git, and a temporary package is no repo.
vi.mock("./configsDiff.ts", () => ({ readConfigsDiff: () => [] }));

afterEach(() => {
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

const heldCount = `r:itm:fixture  "1"  → deleted`;
const countDeletion = { requiredCount: { isDeleted: true } } as const;
const noteRenameWithCountDeletion: PendingAlterations = {
  tables: {
    item: { columns: { optionalNote: { header: "Mine" }, ...countDeletion } },
  },
};

interface HoldCase {
  alterations: PendingAlterations;
  // The item Table as the dry run reads it, given the row's count.
  seed: (count: number) => FakeSheetsService;
  extra: string[];
}

// The note column renamed on the sheet, so only --force sends the alteration's header over it.
const forcedPair: HoldCase = {
  alterations: noteRenameWithCountDeletion,
  seed: (count) =>
    itemWithRenamedNote([{ id: itemRowId, requiredCount: count }]),
  extra: forceNoteHeader,
};
// The note column as the last sync left it, so the rename sends without --force.
const plainPair: HoldCase = {
  alterations: noteRenameWithCountDeletion,
  seed: (count) =>
    seedFixture({
      item: { bodyRows: [{ id: itemRowId, requiredCount: count }] },
    }),
  extra: [],
};
const deletionAlone: HoldCase = {
  alterations: { tables: { item: { columns: countDeletion } } },
  seed: forcedPair.seed,
  extra: [],
};

async function dryRunOutput({ alterations, seed, extra }: HoldCase) {
  const { output } = await runSyncOver({
    sheetsConfig: syncSheetsConfig(alterations),
    transport: fakeSheetsHttpTransport(seed(1)),
    argv: extra,
  });
  return output;
}

// The dry run over a count of 1, then its confirmed send over a count of sendCount.
async function confirmedSend({
  holdCase,
  sendCount,
  folderArgs = [],
}: {
  holdCase: HoldCase;
  sendCount: number;
  folderArgs?: string[];
}) {
  const { alterations, seed, extra } = holdCase;
  const sheetsConfig = syncSheetsConfig(alterations);
  const argv = await confirmedArgv(
    { sheetsConfig, transport: fakeSheetsHttpTransport(seed(1)) },
    extra,
  );
  const fake = seed(sendCount);
  const run = await runSyncOver({
    sheetsConfig,
    transport: fakeSheetsHttpTransport(fake),
    argv: [...argv, ...folderArgs],
  });
  return { ...run, fake };
}

describe("a sync whose deletion flush follows a non-empty flush", () => {
  for (const [label, holdCase] of [
    ["a forced header", forcedPair],
    ["a plain header rename", plainPair],
  ] as const) {
    describe(`after ${label}`, () => {
      it("holds the deleted column's entered value in the dry run", async () => {
        expect(await dryRunOutput(holdCase)).toContain(heldCount);
      });

      it("stops a send whose value changed since the dry run", async () => {
        const { output, exitCode, fake } = await confirmedSend({
          holdCase,
          sendCount: 2,
        });

        expect(exitCode, output).toBe(1);
        expect(output).toContain("STOPPED PARTWAY");
        expect(itemValues(fake)).toContain(2);
      });

      it("lands a send whose value is unchanged", async () => {
        const { output, exitCode, fake } = await confirmedSend({
          holdCase,
          sendCount: 1,
        });

        expect(exitCode, output).toBe(0);
        expect(itemValues(fake)).toContain("Mine");
        expect(itemValues(fake)).not.toContain(1);
      });
    });
  }

  it("snapshots the deleted column's entered values on a forced send", async () => {
    const folder = snapshotsFolder();

    await confirmedSend({
      holdCase: forcedPair,
      sendCount: 1,
      folderArgs: ["--snapshots", folder],
    });

    const [name] = snapshotFiles(folder);
    const file = readJson(join(folder, `${name}`));
    expect(file.snapshot).toMatchObject({
      columns: [
        expect.objectContaining({
          columnId: "c:itm:requiredCount",
          cellsByRowId: { "r:itm:fixture": 1 },
        }),
      ],
    });
  });

  it("still leaves the forced trait itself out of the hold", async () => {
    const output = await dryRunOutput({
      ...forcedPair,
      alterations: {
        tables: { item: { columns: { optionalNote: { header: "Mine" } } } },
      },
    });

    expect(output).not.toContain("== Held");
    expect(output).not.toContain("Token ");
  });
});

// The note formula overwrites one entered note, which restore undoes from the snapshot.
const noteFormula = { optionalNote: { formula: '="computed"' } } as const;
const noteOverwrite: HoldCase = {
  alterations: { tables: { item: { columns: noteFormula } } },
  seed: (count) =>
    seedFixture({
      item: {
        bodyRows: [
          { id: itemRowId, requiredCount: count, optionalNote: "kept" },
        ],
      },
    }),
  extra: [],
};
const noteOverwriteWithCountDeletion: HoldCase = {
  ...noteOverwrite,
  alterations: {
    tables: { item: { columns: { ...noteFormula, ...countDeletion } } },
  },
};

async function plainSend(holdCase: HoldCase, folderArgs: string[] = []) {
  const fake = holdCase.seed(1);
  const run = await runSyncOver({
    sheetsConfig: syncSheetsConfig(holdCase.alterations),
    transport: fakeSheetsHttpTransport(fake),
    argv: ["--send", ...holdCase.extra, ...folderArgs],
  });
  return { ...run, fake };
}

describe("a sync holding only items restore undoes", () => {
  it("names a plain --send as the next step, with no token", async () => {
    const output = await dryRunOutput(noteOverwrite);

    expect(output).toContain("== Held");
    expect(output).not.toContain("Token ");
    expect(output).toContain(
      "Restore undoes every held item: npm run sync -- --send sends this plan.",
    );
  });

  it("sends on a plain --send and keeps its snapshot", async () => {
    const folder = snapshotsFolder();

    const { output, exitCode, fake } = await plainSend(noteOverwrite, [
      "--snapshots",
      folder,
    ]);

    expect(exitCode, output).toBe(0);
    expect(itemValues(fake)).not.toContain("kept");
    expect(snapshotFiles(folder)).toHaveLength(1);
  });
});

describe("a sync holding items of both tiers", () => {
  it("refuses a plain --send at the deletion's flush, sending nothing from it on", async () => {
    const { output, exitCode, fake } = await plainSend(
      noteOverwriteWithCountDeletion,
    );

    expect(exitCode, output).toBe(1);
    expect(output).toContain("STOPPED PARTWAY");
    expect(itemValues(fake)).not.toContain("kept");
    expect(itemValues(fake)).toContain(1);
  });

  it("gives the same token whatever the restorable items hold", async () => {
    // One package for both, since the token binds the target.
    const sheetsConfig = syncSheetsConfig(
      noteOverwriteWithCountDeletion.alterations,
    );
    const otherNote = seedFixture({
      item: {
        bodyRows: [{ id: itemRowId, requiredCount: 1, optionalNote: "other" }],
      },
    });
    const { output: kept } = await runSyncOver({
      sheetsConfig,
      transport: fakeSheetsHttpTransport(
        noteOverwriteWithCountDeletion.seed(1),
      ),
      argv: [],
    });
    const { output: other } = await runSyncOver({
      sheetsConfig,
      transport: fakeSheetsHttpTransport(otherNote),
      argv: [],
    });

    expect(kept).toContain('"kept"');
    expect(other).toContain('"other"');
    expect(tokenOf(kept)).toBeDefined();
    expect(tokenOf(other)).toBe(tokenOf(kept));
  });

  it("sends both with the token, which covers only the unrestorable items", async () => {
    const { output, exitCode, fake } = await confirmedSend({
      holdCase: noteOverwriteWithCountDeletion,
      sendCount: 1,
    });

    expect(exitCode, output).toBe(0);
    expect(itemValues(fake)).not.toContain("kept");
    expect(itemValues(fake)).not.toContain(1);
  });
});

describe("a sync whose only flush deletes a column", () => {
  it("holds the deleted column's entered value in the dry run", async () => {
    expect(await dryRunOutput(deletionAlone)).toContain(heldCount);
  });

  it("stops a send whose value changed since the dry run", async () => {
    const { output, exitCode, fake } = await confirmedSend({
      holdCase: deletionAlone,
      sendCount: 2,
    });

    expect(exitCode, output).toBe(1);
    expect(itemValues(fake)).toContain(2);
  });
});

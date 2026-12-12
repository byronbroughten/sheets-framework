// The scripts project installs no configs, and syncCoordinatorTestSupport reads them as it loads.
import "../dev/installDevConfigs.ts";

import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";

import { Val } from "@byronbroughten/utils/val";
import { afterEach, describe, expect, it, vi } from "vitest";

import type { SheetsHttpTransport } from "../src/00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import type { DropdownStyleReset } from "../src/00_Source/RawSource/RawSource.ts";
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
import type {
  FakeCell,
  FakeSheetsService,
} from "../src/testSupport/fakeSheetsService.ts";
import { runRestoreOver } from "./choreFixture.ts";
import { edit, writeSheetCell } from "./restoreFixture.ts";
import { type CapturedRun, capturedRun } from "./runnerFixture.ts";
import type { SheetsConfig } from "./sheetsConfig.ts";
import { onlySnapshot, snapshotsFolder } from "./snapshotFixture.ts";
import type { SnapshotFileWriter } from "./SnapshotFolder.ts";
import {
  forceNoteHeader,
  heldSendArgv,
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
const topRowIndex = tableLayout.headerZoneDepth;
// bodyRowsWithNote's second row, the one holding a note.
const notedRowIndex = tableLayout.headerZoneDepth + 1;
const countColIndex = Object.keys(itemColumns).indexOf("requiredCount");
const idColIndex = Object.keys(itemColumns).indexOf("id");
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
        requiredCount: { isDeleted: true },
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
  columnConfigsPath: string;
  sent: CapturedRun;
  // Each URL requested, the restore's too.
  requestUrls: string[];
  // The send runs on no dropdownStyleReset setting; the restore runs on the one given, or none.
  restore: (options?: {
    argv?: string[];
    dropdownStyleReset?: DropdownStyleReset;
  }) => Promise<CapturedRun>;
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
  const { transport, requestUrls } = recordingTransport(fake);
  const argv = isHeld
    ? await heldSendArgv({ sheetsConfig, transport }, forced)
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
    columnConfigsPath: join(sheetsConfig.generatedDir, "columnConfigs.ts"),
    sent,
    requestUrls,
    restore: ({
      argv: restoreArgv = [],
      dropdownStyleReset = undefined,
    } = {}) =>
      runRestoreOver({
        sheetsConfig: withDropdownStyleReset(sheetsConfig, dropdownStyleReset),
        transport,
        argv: [onlySnapshot(folder).name, ...restoreArgv],
      }),
  };
}

// The package with an endpoint module exporting the setting, or as it is when there's none.
function withDropdownStyleReset(
  sheetsConfig: SheetsConfig,
  setting: DropdownStyleReset | undefined,
): SheetsConfig {
  if (setting === undefined) return sheetsConfig;
  const endpointModule = join(sheetsConfig.dir, "endpoints.mjs");
  writeFileSync(
    endpointModule,
    `export const dropdownStyleReset = ${JSON.stringify(setting)};\n`,
  );
  return { ...sheetsConfig, endpointModule };
}

interface RecordingTransport {
  transport: SheetsHttpTransport;
  requestUrls: string[];
}

function recordingTransport(fake: FakeSheetsService): RecordingTransport {
  const answer = fakeSheetsHttpTransport(fake);
  const requestUrls: string[] = [];
  return {
    requestUrls,
    transport: (request) => {
      requestUrls.push(request.url);
      return answer(request);
    },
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

interface TypedItemCell {
  rowIndex: number;
  colIndex: number;
  text: string;
}

// A person's edit of one Item cell.
function typeInCell(
  fake: FakeSheetsService,
  { text, ...cell }: TypedItemCell,
): void {
  edit(fake, [
    writeSheetCell({ sheetGid: itemGid, ...cell }, { stringValue: text }),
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
    typeInCell(fake, {
      rowIndex: headerRowIndex,
      colIndex: noteColIndex,
      text: noteRecord.before,
    });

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
    typeInCell(fake, {
      rowIndex: headerRowIndex,
      colIndex: countColIndex,
      text: "Later",
    });
    typeInCell(fake, {
      rowIndex: notedRowIndex,
      colIndex: noteColIndex,
      text: "typed",
    });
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
    typeInCell(fake, {
      rowIndex: headerRowIndex,
      colIndex: noteColIndex,
      text: "Later",
    });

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
    typeInCell(fake, {
      rowIndex: headerRowIndex,
      colIndex: countColIndex,
      text: "Later",
    });

    const { output, exitCode } = await restore({ argv: ["--leave-changed"] });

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

const noteRequired: PendingAlterations = {
  tables: { item: { columns: { optionalNote: { canBeEmpty: false } } } },
};
const noteRequiredRecord = {
  trait: "canBeEmpty",
  table: "Item",
  columnId: itemColumns.optionalNote.columnId,
  header: itemColumns.optionalNote.header,
  canBeEmptyBefore: true,
  canBeEmptyAfter: false,
};
const noteRequiredLabel = `Item › ${itemColumns.optionalNote.header}, canBeEmpty`;
const staleHeader =
  "the column configs' header stays stale until the next bare sync";

// A held overwrite of the note column's cells beside its canBeEmpty change.
function overwriteAndRequire(): Promise<SyncSend> {
  return syncSend({
    isHeld: true,
    alterations: {
      tables: {
        item: {
          columns: {
            optionalNote: { formula: '="computed"', canBeEmpty: false },
          },
        },
      },
    },
  });
}

function isNoteLine(line: string): boolean {
  return line.includes(
    `"columnId": ${JSON.stringify(itemColumns.optionalNote.columnId)}`,
  );
}

function withNoteCanBeEmpty({
  text,
  canBeEmpty,
}: {
  text: string;
  canBeEmpty: boolean;
}): string {
  return text
    .split("\n")
    .map((line) =>
      isNoteLine(line)
        ? line.replace(
            /"canBeEmpty": (true|false)/,
            `"canBeEmpty": ${String(canBeEmpty)}`,
          )
        : line,
    )
    .join("\n");
}

// A later regeneration that no longer holds the note column.
function withoutNoteLine(text: string): string {
  return text
    .split("\n")
    .filter((line) => !isNoteLine(line))
    .join("\n");
}

function editFile(path: string, edit: (text: string) => string): string {
  const text = edit(readFileSync(path, "utf8"));
  writeFileSync(path, text);
  return text;
}

describe("restore of a sync send's canBeEmpty change", () => {
  it("puts back the value the snapshot file recorded, leaving the rest of the column configs as the send left them", async () => {
    const { fake, before, folder, columnConfigsPath, restore } = await syncSend(
      { alterations: noteRequired },
    );
    const sentText = readFileSync(columnConfigsPath, "utf8");
    expect(withNoteCanBeEmpty({ text: sentText, canBeEmpty: false })).toBe(
      sentText,
    );
    expect(savedTraits(folder)).toEqual([
      {
        ...noteRequiredRecord,
        sheetGid: itemGid,
        tabTitle: "Item",
        tableId: "item",
        columnIdRowIndex: 0,
      },
    ]);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    const restoredText = readFileSync(columnConfigsPath, "utf8");
    expect(restoredText).not.toBe(sentText);
    expect(restoredText).toBe(
      withNoteCanBeEmpty({ text: sentText, canBeEmpty: true }),
    );
    expect(itemGrid(fake)).toEqual(before);
    expect(output).toContain(`restored:\n  ${noteRequiredLabel}`);
    expect(output).toContain(staleHeader);
  });

  it("writes nothing over a value already back as it was", async () => {
    const { columnConfigsPath, restore } = await syncSend({
      alterations: noteRequired,
    });
    const backText = editFile(columnConfigsPath, (text) =>
      withNoteCanBeEmpty({ text, canBeEmpty: true }),
    );

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(readFileSync(columnConfigsPath, "utf8")).toBe(backText);
    expect(output).not.toContain(noteRequiredLabel);
    expect(output).not.toContain(staleHeader);
  });
});

describe("restore when a canBeEmpty changed in the column configs since the send", () => {
  it("writes nothing to the sheet or the file, naming it and a changed cell in one refusal", async () => {
    const { fake, columnConfigsPath, restore } = await overwriteAndRequire();
    typeInCell(fake, {
      rowIndex: notedRowIndex,
      colIndex: noteColIndex,
      text: "typed",
    });
    const leftText = editFile(columnConfigsPath, withoutNoteLine);
    const left = itemGrid(fake);

    const { output, exitCode } = await restore();

    expect(exitCode).toBe(1);
    expect(output).toContain(refused);
    expect(output).toContain(`  ${noteRequiredLabel}`);
    expect(output).toContain(
      `Item › ${itemColumns.optionalNote.header}, row ID r:itm:second`,
    );
    expect(itemGrid(fake)).toEqual(left);
    expect(readFileSync(columnConfigsPath, "utf8")).toBe(leftText);
  });

  it("leaves and names it with --leave-changed, restoring the cells", async () => {
    const { fake, before, columnConfigsPath, restore } =
      await overwriteAndRequire();
    const leftText = editFile(columnConfigsPath, withoutNoteLine);

    const { output, exitCode } = await restore({ argv: ["--leave-changed"] });

    expect(exitCode, output).toBeUndefined();
    expect(itemGrid(fake)[notedRowIndex]).toEqual(before[notedRowIndex]);
    expect(readFileSync(columnConfigsPath, "utf8")).toBe(leftText);
    expect(output).toContain(`${leftSection}\n  ${noteRequiredLabel}`);
    expect(output).not.toContain(staleHeader);
  });
});

// Item's first column, left of the count, so its return shifts every other column.
const shiftingColIndex = 0;
const shiftingColumn = Val.assert(
  Object.keys(itemColumns)[shiftingColIndex],
  "Item's first column",
);

// Item's column types as the previous configs record them, so only an alteration changes one.
const recordedTypes: Record<number, string> = Object.fromEntries(
  Object.keys(itemColumns).map((_, colIndex) => [
    colIndex,
    colIndex === countColIndex ? "DOUBLE" : "TEXT",
  ]),
);
const countBefore = { type: "DOUBLE", rule: null };
const countAfter = {
  type: "CURRENCY",
  rule: { condition: "NUMBER_GREATER", values: ["0"] },
};
const countRetype: PendingAlterations = {
  tables: { item: { columns: { requiredCount: { columnType: countAfter } } } },
};
const renameAndRetype: PendingAlterations = {
  tables: {
    item: {
      columns: {
        optionalNote: { header: "Mine" },
        requiredCount: { columnType: countAfter },
      },
    },
  },
};
const countRecord = {
  trait: "columnType",
  table: "Item",
  columnId: itemColumns.requiredCount.columnId,
  before: countBefore,
  after: countAfter,
};
const countTypeLabel = `Item › ${itemColumns.requiredCount.header}, column type and rule`;
const secondRowId = "r:itm:second";

function typedItem(): FakeSheetsService {
  return seedFixture({
    item: {
      bodyRows: bodyRowsWithNote,
      columnTypes: recordedTypes,
    },
  });
}

type ColumnProperties = GoogleAppsScript.Sheets.Schema.TableColumnProperties;

function itemColumnProperties(fake: FakeSheetsService): ColumnProperties[] {
  return structuredClone(
    fake.grid.sheet(itemGid).tables[0]?.columnProperties ?? [],
  );
}

// A person's later retype of the count column, as Sheets' column menu sends it.
function retypeCount(fake: FakeSheetsService, columnType: string): void {
  const columnProperties = itemColumnProperties(fake).map((column) =>
    (column.columnIndex ?? 0) === countColIndex
      ? { ...column, columnType, dataValidationRule: undefined }
      : column,
  );
  edit(fake, [
    {
      updateTable: {
        table: { tableId: "item", columnProperties },
        fields: "columnProperties",
      },
    },
  ]);
}

describe("restore of a sync send's column type change", () => {
  it("puts back the type and rule the snapshot file recorded, every other column keeping its own", async () => {
    const fake = typedItem();
    const columnsBefore = itemColumnProperties(fake);
    const { folder, restore } = await syncSend({
      alterations: countRetype,
      isHeld: true,
      fake,
    });
    expect(itemColumnProperties(fake)[countColIndex]).toMatchObject({
      columnType: "CURRENCY",
      dataValidationRule: { condition: { type: "NUMBER_GREATER" } },
    });
    expect(savedTraits(folder)).toEqual([
      {
        ...countRecord,
        sheetGid: itemGid,
        tabTitle: "Item",
        tableId: "item",
        header: itemColumns.requiredCount.header,
        columnIdRowIndex: 0,
        numberFormats: {
          before: { [itemRowId]: null, [secondRowId]: null },
          after: { [itemRowId]: null, [secondRowId]: null },
        },
      },
    ]);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(itemColumnProperties(fake)).toEqual(columnsBefore);
    expect(output).toContain(`restored:\n  ${countTypeLabel}`);
  });

  it("names the column by a header restored in the same Table", async () => {
    const fake = typedItem();
    const columnsBefore = itemColumnProperties(fake);
    const { before, restore } = await syncSend({
      alterations: renameAndRetype,
      isHeld: true,
      fake,
    });

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(itemColumnProperties(fake)).toEqual(columnsBefore);
    expect(itemGrid(fake)).toEqual(before);
  });

  it("writes nothing over a type changed since the send, naming it in the refusal beside a changed header and cell", async () => {
    const fake = typedItem();
    const { restore } = await syncSend({
      alterations: {
        tables: {
          item: {
            columns: {
              optionalNote: { header: "Mine", formula: '="computed"' },
              requiredCount: { columnType: countAfter },
            },
          },
        },
      },
      isHeld: true,
      fake,
    });
    retypeCount(fake, "DATE");
    typeInCell(fake, {
      rowIndex: headerRowIndex,
      colIndex: noteColIndex,
      text: "Later",
    });
    typeInCell(fake, {
      rowIndex: notedRowIndex,
      colIndex: noteColIndex,
      text: "typed",
    });
    const columnsLeft = itemColumnProperties(fake);
    const gridLeft = itemGrid(fake);

    const { output, exitCode } = await restore();

    expect(exitCode).toBe(1);
    expect(output).toContain(refused);
    expect(output).toContain(countTypeLabel);
    expect(output).toContain(`Item › ${noteRecord.before}, header`);
    expect(output).toContain(
      `Item › ${noteRecord.before}, row ID r:itm:second`,
    );
    expect(itemColumnProperties(fake)).toEqual(columnsLeft);
    expect(itemGrid(fake)).toEqual(gridLeft);
  });

  it("leaves and names it with --leave-changed, restoring the header", async () => {
    const fake = typedItem();
    const { restore } = await syncSend({
      alterations: renameAndRetype,
      isHeld: true,
      fake,
    });
    retypeCount(fake, "DATE");

    const { output, exitCode } = await restore({ argv: ["--leave-changed"] });

    expect(exitCode, output).toBeUndefined();
    expect(itemColumnProperties(fake)[countColIndex]).toMatchObject({
      columnType: "DATE",
    });
    expect(headerOf(fake, noteColIndex)).toBe(noteRecord.before);
    expect(output).toContain(`${leftSection}\n  ${countTypeLabel}`);
  });

  it("keeps each standing column's type where a column the send deleted comes back beside it", async () => {
    const fake = typedItem();
    const columnsBefore = itemColumnProperties(fake);
    const { restore } = await syncSend({
      alterations: {
        tables: {
          item: {
            columns: {
              requiredCount: { columnType: countAfter },
              [shiftingColumn]: { isDeleted: true },
            },
          },
        },
      },
      isHeld: true,
      fake,
    });

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    const standing = (columns: ColumnProperties[]): ColumnProperties[] =>
      columns.filter((_, colIndex) => colIndex !== shiftingColIndex);
    expect(standing(itemColumnProperties(fake))).toEqual(
      standing(columnsBefore),
    );
  });

  it("writes nothing over a type already back as it was", async () => {
    const fake = typedItem();
    const columnsBefore = itemColumnProperties(fake);
    const { restore } = await syncSend({
      alterations: countRetype,
      isHeld: true,
      fake,
    });
    edit(fake, [
      {
        updateTable: {
          table: { tableId: "item", columnProperties: columnsBefore },
          fields: "columnProperties",
        },
      },
    ]);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(itemColumnProperties(fake)).toEqual(columnsBefore);
    expect(output).not.toContain(countTypeLabel);
  });
});

const versionHistoryLine =
  "the snapshot saves no dropdown style, so put back that Table's type or rule with its dropdown styles from the spreadsheet's version history";

// A count retype sent, then a person's dropdown on the note column, which a write of Item's column properties would reset the style of.
async function retypeThenDropdown(): Promise<SyncSend> {
  const send = await syncSend({
    alterations: countRetype,
    isHeld: true,
    fake: typedItem(),
  });
  const columnProperties = itemColumnProperties(send.fake).map((column) =>
    (column.columnIndex ?? 0) === noteColIndex
      ? {
          ...column,
          columnType: "DROPDOWN",
          dataValidationRule: {
            condition: {
              type: "ONE_OF_LIST",
              values: [{ userEnteredValue: "a" }],
            },
          },
        }
      : column,
  );
  edit(send.fake, [
    {
      updateTable: {
        table: { tableId: "item", columnProperties },
        fields: "columnProperties",
      },
    },
  ]);
  return send;
}

describe("restore of a column type change beside a dropdown", () => {
  it('writes nothing under "ask", naming the type and version history', async () => {
    const { fake, restore } = await retypeThenDropdown();
    const columnsLeft = itemColumnProperties(fake);

    const { output, exitCode } = await restore({ dropdownStyleReset: "ask" });

    expect(exitCode).toBe(1);
    expect(output).toContain(refused);
    expect(output).toContain(countTypeLabel);
    expect(output).toContain(versionHistoryLine);
    expect(itemColumnProperties(fake)).toEqual(columnsLeft);
  });

  it('leaves and names it under "ask" with --leave-changed', async () => {
    const { fake, restore } = await retypeThenDropdown();

    const { output, exitCode } = await restore({
      argv: ["--leave-changed"],
      dropdownStyleReset: "ask",
    });

    expect(exitCode, output).toBeUndefined();
    expect(itemColumnProperties(fake)[countColIndex]).toMatchObject({
      columnType: "CURRENCY",
    });
    expect(output).toContain(
      `left as it is, since writing it would reset its Table's dropdown styles:\n  ${countTypeLabel}`,
    );
    expect(output).toContain(versionHistoryLine);
  });

  it('puts the type back under "allow"', async () => {
    const { fake, restore } = await retypeThenDropdown();

    const { output, exitCode } = await restore({ dropdownStyleReset: "allow" });

    expect(exitCode, output).toBeUndefined();
    expect(itemColumnProperties(fake)[countColIndex]).toMatchObject({
      columnType: "DOUBLE",
    });
    expect(itemColumnProperties(fake)[noteColIndex]).toMatchObject({
      columnType: "DROPDOWN",
    });
    expect(output).toContain(`restored:\n  ${countTypeLabel}`);
  });
});

function countCell(numberFormatType: string): FakeCell {
  return { value: 3, numberFormatType };
}

interface FormattedItemProps {
  before?: FakeCell;
  sent?: FakeCell;
}

// Two counts, by default numbers, the first reformatted by the send's first batch update, by default as currency, as a type send could.
function formattedItem({
  before = countCell("NUMBER"),
  sent = countCell("CURRENCY"),
}: FormattedItemProps = {}): FakeSheetsService {
  let isSent = false;
  return seedFixture({
    item: {
      bodyRows: [
        { id: itemRowId, requiredCount: before },
        { id: secondRowId, requiredCount: before },
      ],
      columnTypes: recordedTypes,
    },
    service: {
      afterEachBatchUpdate(spreadsheet) {
        if (isSent) return;
        isSent = true;
        const row = Val.assert(
          spreadsheet.sheets[0]?.rows[topRowIndex],
          "Item's top row",
        );
        row[countColIndex] = sent;
      },
    },
  });
}

// Each count's number format type, top row first.
function countFormats(fake: FakeSheetsService): unknown[] {
  return fake.grid
    .sheet(itemGid)
    .rows()
    .slice(topRowIndex)
    .map((row) => {
      const cell = row[countColIndex];
      return typeof cell === "object" && cell !== null
        ? cell.numberFormatType
        : undefined;
    });
}

// A person's later format change of the second count.
function reformatSecondCount(fake: FakeSheetsService): void {
  edit(fake, [
    {
      updateCells: {
        range: {
          sheetId: itemGid,
          startRowIndex: topRowIndex + 1,
          endRowIndex: topRowIndex + 2,
          startColumnIndex: countColIndex,
          endColumnIndex: countColIndex + 1,
        },
        rows: [
          {
            values: [{ userEnteredFormat: { numberFormat: { type: "DATE" } } }],
          },
        ],
        fields: "userEnteredFormat.numberFormat",
      },
    },
  ]);
}

// A person's copy of the top row's ID onto the second.
function shareTopRowId(fake: FakeSheetsService): void {
  typeInCell(fake, {
    rowIndex: topRowIndex + 1,
    colIndex: idColIndex,
    text: itemRowId,
  });
}

function isFormatRead(url: string): boolean {
  return url.includes("userEnteredFormat");
}

describe("restore of the number formats a sync send's column type change could change", () => {
  it("records each count's format before and after the send by row ID, and puts back the ones before", async () => {
    const fake = formattedItem();
    const { folder, restore } = await syncSend({
      alterations: countRetype,
      isHeld: true,
      fake,
    });
    expect(countFormats(fake)).toEqual(["CURRENCY", "NUMBER"]);
    expect(savedTraits(folder)).toMatchObject([
      {
        trait: "columnType",
        numberFormats: {
          before: {
            [itemRowId]: { type: "NUMBER" },
            [secondRowId]: { type: "NUMBER" },
          },
          after: {
            [itemRowId]: { type: "CURRENCY" },
            [secondRowId]: { type: "NUMBER" },
          },
        },
      },
    ]);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(countFormats(fake)).toEqual(["NUMBER", "NUMBER"]);
    expect(output).toContain(`restored:\n  ${countTypeLabel}`);
  });

  it("writes nothing over a format changed since the send, naming its column type in the refusal beside a changed cell", async () => {
    const fake = formattedItem();
    const { restore } = await syncSend({
      alterations: {
        tables: {
          item: {
            columns: {
              optionalNote: { formula: '="computed"' },
              requiredCount: { columnType: countAfter },
            },
          },
        },
      },
      isHeld: true,
      fake,
    });
    reformatSecondCount(fake);
    typeInCell(fake, {
      rowIndex: notedRowIndex,
      colIndex: noteColIndex,
      text: "typed",
    });
    const columnsLeft = itemColumnProperties(fake);
    const gridLeft = itemGrid(fake);

    const { output, exitCode } = await restore();

    expect(exitCode).toBe(1);
    expect(output).toContain(refused);
    expect(output).toContain(countTypeLabel);
    expect(output).toContain(
      `Item › ${noteRecord.before}, row ID ${secondRowId}`,
    );
    expect(countFormats(fake)).toEqual(["CURRENCY", "DATE"]);
    expect(itemColumnProperties(fake)).toEqual(columnsLeft);
    expect(itemGrid(fake)).toEqual(gridLeft);
  });

  it("leaves the type and formats as they are with --leave-changed, restoring the header", async () => {
    const fake = formattedItem();
    const { restore } = await syncSend({
      alterations: renameAndRetype,
      isHeld: true,
      fake,
    });
    reformatSecondCount(fake);

    const { output, exitCode } = await restore({ argv: ["--leave-changed"] });

    expect(exitCode, output).toBeUndefined();
    expect(countFormats(fake)).toEqual(["CURRENCY", "DATE"]);
    expect(itemColumnProperties(fake)[countColIndex]).toMatchObject({
      columnType: "CURRENCY",
    });
    expect(headerOf(fake, noteColIndex)).toBe(noteRecord.before);
    expect(output).toContain(`${leftSection}\n  ${countTypeLabel}`);
  });

  it("puts back every format that differs where the file records none after the send", async () => {
    const fake = formattedItem();
    const { folder, restore } = await syncSend({
      alterations: countRetype,
      isHeld: true,
      fake,
    });
    const path = join(folder, onlySnapshot(folder).name);
    const file = JSON.parse(readFileSync(path, "utf8")) as {
      snapshot: { traits: { numberFormats: { after?: unknown } }[] };
    };
    for (const { numberFormats } of file.snapshot.traits) {
      delete numberFormats.after;
    }
    writeFileSync(path, JSON.stringify(file));
    reformatSecondCount(fake);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(countFormats(fake)).toEqual(["NUMBER", "NUMBER"]);
  });

  it("puts back a format whose pattern alone the send changed", async () => {
    const before = {
      value: 3,
      numberFormatType: "NUMBER",
      numberFormatPattern: "0.00",
    };
    const sent = { ...before, numberFormatPattern: "0" };
    const fake = formattedItem({ before, sent });
    const { restore } = await syncSend({
      alterations: countRetype,
      isHeld: true,
      fake,
    });
    const topCount = (): FakeCell | undefined =>
      fake.grid.sheet(itemGid).rows()[topRowIndex]?.[countColIndex];
    expect(topCount()).toEqual(sent);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(topCount()).toEqual(before);
  });

  it("refuses where rows it would format share a row ID now, --leave-changed or not", async () => {
    const fake = formattedItem();
    const { restore } = await syncSend({
      alterations: countRetype,
      isHeld: true,
      fake,
    });
    shareTopRowId(fake);
    const columnsLeft = itemColumnProperties(fake);

    for (const argv of [[], ["--leave-changed"]]) {
      const { output, exitCode } = await restore({ argv });

      expect(exitCode).toBe(1);
      expect(output).toContain(refused);
      expect(output).toContain(
        `Item: ${itemRowId} on sheet rows ${topRowIndex + 1}, ${topRowIndex + 2}`,
      );
      expect(countFormats(fake)).toEqual(["CURRENCY", "NUMBER"]);
      expect(itemColumnProperties(fake)).toEqual(columnsLeft);
    }
  });

  it("restores the type where rows sharing a row ID have no format to put back", async () => {
    const fake = formattedItem({ sent: countCell("NUMBER") });
    const columnsBefore = itemColumnProperties(fake);
    const { restore } = await syncSend({
      alterations: countRetype,
      isHeld: true,
      fake,
    });
    shareTopRowId(fake);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(itemColumnProperties(fake)).toEqual(columnsBefore);
  });

  it("reads no number format on a dry run", async () => {
    const { transport, requestUrls } = recordingTransport(formattedItem());

    await runSyncOver({
      sheetsConfig: syncSheetsConfig(countRetype),
      transport,
      argv: [],
    });

    expect(requestUrls.length).toBeGreaterThan(0);
    expect(requestUrls.filter(isFormatRead)).toEqual([]);
  });

  it("reads no number format on a send that changes no column type", async () => {
    const { sent, requestUrls } = await syncSend({ fake: formattedItem() });

    expect(sent.output).toContain("SENT:");
    expect(requestUrls.filter(isFormatRead)).toEqual([]);
  });
});

const computed = '="computed"';
const formulaSend: PendingAlterations = {
  tables: { item: { columns: { optionalNote: { formula: computed } } } },
};

// Two Item rows whose note formulas differ, or are blank where none is given.
function itemWithNoteFormulas(
  formulas: [string | undefined, string | undefined],
): FakeSheetsService {
  const fake = seedFixture({
    item: { bodyRows: [{ id: itemRowId }, { id: secondRowId }] },
  });
  edit(
    fake,
    formulas.flatMap((formula, offset) =>
      formula === undefined
        ? []
        : [
            writeSheetCell(
              {
                sheetGid: itemGid,
                rowIndex: topRowIndex + offset,
                colIndex: noteColIndex,
              },
              { formulaValue: formula },
            ),
          ],
    ),
  );
  return fake;
}

function noteAt(fake: FakeSheetsService, rowIndex: number): unknown {
  return itemGrid(fake)[rowIndex]?.[noteColIndex];
}

describe("restore of a sync send's formula fill", () => {
  it("puts back each row's own formula, which the snapshot file records by row ID", async () => {
    const { fake, before, folder, restore } = await syncSend({
      alterations: formulaSend,
      fake: itemWithNoteFormulas(['="top"', '="own"']),
    });
    expect(noteAt(fake, notedRowIndex)).toBe(computed);
    expect(savedTraits(folder)).toMatchObject([
      {
        trait: "formula",
        table: "Item",
        columnId: itemColumns.optionalNote.columnId,
        before: '="top"',
        after: computed,
        formulasByRowId: { [itemRowId]: '="top"', [secondRowId]: '="own"' },
      },
    ]);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(itemGrid(fake)).toEqual(before);
    expect(output).toContain(
      `restored:\n  Item › ${itemColumns.optionalNote.header}, formula`,
    );
  });

  it("gives a row added since that holds the send's formula the earlier top formula", async () => {
    const { fake, restore } = await syncSend({
      alterations: formulaSend,
      fake: itemWithNoteFormulas(['="top"', '="own"']),
    });
    typeInCell(fake, {
      rowIndex: notedRowIndex,
      colIndex: idColIndex,
      text: "r:itm:new",
    });

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(noteAt(fake, topRowIndex)).toBe('="top"');
    expect(noteAt(fake, notedRowIndex)).toBe('="top"');
  });

  it("clears the rows of a column that had no formula", async () => {
    const { fake, before, restore } = await syncSend({
      alterations: formulaSend,
      fake: itemWithNoteFormulas([undefined, undefined]),
    });
    typeInCell(fake, {
      rowIndex: notedRowIndex,
      colIndex: idColIndex,
      text: "r:itm:new",
    });

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(noteAt(fake, topRowIndex)).toBe(before[topRowIndex]?.[noteColIndex]);
    expect(noteAt(fake, notedRowIndex) ?? "").toBe("");
  });

  it("refuses over a row whose formula changed since, naming it beside a changed header", async () => {
    const { fake, restore } = await syncSend({
      alterations: {
        tables: {
          item: {
            columns: {
              optionalNote: { formula: computed },
              requiredCount: { header: "Tally" },
            },
          },
        },
      },
      fake: itemWithNoteFormulas(['="top"', '="own"']),
    });
    typeInCell(fake, {
      rowIndex: notedRowIndex,
      colIndex: noteColIndex,
      text: "typed",
    });
    typeInCell(fake, {
      rowIndex: headerRowIndex,
      colIndex: countColIndex,
      text: "Later",
    });
    const left = itemGrid(fake);

    const { output, exitCode } = await restore();

    expect(exitCode).toBe(1);
    expect(output).toContain(refused);
    expect(output).toContain(
      `Item › ${itemColumns.optionalNote.header}, row ID ${secondRowId}, formula`,
    );
    expect(output).toContain(
      `Item › ${itemColumns.requiredCount.header}, header`,
    );
    expect(itemGrid(fake)).toEqual(left);
  });

  it("leaves and names that row with --leave-changed, restoring the others", async () => {
    const { fake, restore } = await syncSend({
      alterations: formulaSend,
      fake: itemWithNoteFormulas(['="top"', '="own"']),
    });
    typeInCell(fake, {
      rowIndex: notedRowIndex,
      colIndex: noteColIndex,
      text: "typed",
    });

    const { output, exitCode } = await restore({ argv: ["--leave-changed"] });

    expect(exitCode, output).toBeUndefined();
    expect(noteAt(fake, topRowIndex)).toBe('="top"');
    expect(noteAt(fake, notedRowIndex)).toBe("typed");
    expect(output).toContain(
      `${leftSection}\n  Item › ${itemColumns.optionalNote.header}, row ID ${secondRowId}, formula`,
    );
  });

  it("leaves a column's saved rows to that column's record", async () => {
    const fake = itemWithNoteFormulas(['="top"', undefined]);
    typeInCell(fake, {
      rowIndex: notedRowIndex,
      colIndex: noteColIndex,
      text: "kept",
    });
    const { before, folder, restore } = await syncSend({
      isHeld: true,
      alterations: formulaSend,
      fake,
    });
    expect(savedTraits(folder)).toMatchObject([{ trait: "formula" }]);
    typeInCell(fake, {
      rowIndex: topRowIndex,
      colIndex: noteColIndex,
      text: "typed",
    });

    const refusal = await restore();

    expect(refusal.exitCode).toBe(1);
    expect(refusal.output).toContain(`row ID ${itemRowId}`);
    expect(refusal.output).not.toContain(", formula");

    edit(fake, [
      writeSheetCell(
        { sheetGid: itemGid, rowIndex: topRowIndex, colIndex: noteColIndex },
        { formulaValue: computed },
      ),
    ]);
    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(itemGrid(fake)).toEqual(before);
  });
});

describe("a sync send's trait records", () => {
  it("are in the file of a send stopped partway", async () => {
    let writeCount = 0;
    const { fake, folder, sent, restore } = await syncSend({
      isHeld: true,
      alterations: renameAndDelete,
      fake: itemWithCount(),
      writeSnapshotFile: ({ path, text }) => {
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
      writeSnapshotFile: ({ path, text }) => {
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
});

describe("restore of a sync --force send's header", () => {
  function forcedSend(): Promise<SyncSend> {
    return syncSend({
      forced: forceNoteHeader,
      fake: itemWithRenamedNote([{ id: itemRowId, requiredCount: 1 }]),
    });
  }

  it("records the live header it sent over, and leaves nothing to version history", async () => {
    const { folder } = await forcedSend();

    expect(savedTraits(folder)).toMatchObject([
      { ...noteRecord, header: "Theirs", before: "Theirs" },
    ]);
    expect(onlySnapshot(folder).file).toMatchObject({
      snapshot: { versionHistoryItems: [] },
    });
  });

  it("puts that live header back", async () => {
    const { fake, restore } = await forcedSend();
    expect(headerOf(fake, noteColIndex)).toBe("Mine");

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(headerOf(fake, noteColIndex)).toBe("Theirs");
  });
});

const countHeadings: PendingAlterations = {
  tables: {
    item: {
      columns: {
        requiredCount: { groupHeading1: "Counts", groupHeading2: "Due" },
      },
    },
  },
};
const heading1RowIndex =
  headerRowIndex - tableLayout.headRowOffsets.groupHeading1;
const heading2RowIndex =
  headerRowIndex - tableLayout.headRowOffsets.groupHeading2;
const countLabel = `Item › ${itemColumns.requiredCount.header}`;

function countHeadingCells(fake: FakeSheetsService): unknown[] {
  const grid = itemGrid(fake);
  return [heading1RowIndex, heading2RowIndex].map(
    (rowIndex) => grid[rowIndex]?.[countColIndex] ?? "",
  );
}

describe("restore of a sync send's group headings", () => {
  function headingsSend(): Promise<SyncSend> {
    return syncSend({ alterations: countHeadings });
  }

  it("clears both headings where the cells were blank, each recorded as its own trait", async () => {
    const { fake, folder, restore } = await headingsSend();
    expect(countHeadingCells(fake)).toEqual(["Counts", "Due"]);
    const place = {
      sheetGid: itemGid,
      tabTitle: "Item",
      table: "Item",
      tableId: "item",
      columnId: itemColumns.requiredCount.columnId,
      header: itemColumns.requiredCount.header,
      columnIdRowIndex: 0,
    };
    expect(savedTraits(folder)).toEqual([
      { ...place, trait: "groupHeading1", before: "", after: "Counts" },
      { ...place, trait: "groupHeading2", before: "", after: "Due" },
    ]);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(countHeadingCells(fake)).toEqual(["", ""]);
    expect(output).toContain(
      `restored:\n  ${countLabel}, group heading 1\n  ${countLabel}, group heading 2`,
    );
  });

  it("puts back the live heading and checkbox a forced send wrote over", async () => {
    const fake = seedFixture({
      item: { actionRowCells: { id: false, requiredCount: true } },
    });
    typeInCell(fake, {
      rowIndex: heading1RowIndex,
      colIndex: countColIndex,
      text: "Theirs",
    });
    const { before, restore } = await syncSend({
      alterations: countHeadings,
      fake,
      forced: [
        "--force",
        "item/requiredCount/groupHeading1",
        "--force",
        "item/requiredCount/groupHeading2",
      ],
    });
    expect(countHeadingCells(fake)).toEqual(["Counts", "Due"]);

    const { output, exitCode } = await restore();

    expect(exitCode, output).toBeUndefined();
    expect(countHeadingCells(fake)).toEqual(["Theirs", true]);
    expect(itemGrid(fake)).toEqual(before);
  });

  it("refuses over a heading changed since the send, and with --leave-changed restores the other", async () => {
    const { fake, restore } = await headingsSend();
    typeInCell(fake, {
      rowIndex: heading1RowIndex,
      colIndex: countColIndex,
      text: "Later",
    });

    const refusal = await restore();

    expect(refusal.exitCode).toBe(1);
    expect(refusal.output).toContain(refused);
    expect(refusal.output).toContain(`${countLabel}, group heading 1`);
    expect(countHeadingCells(fake)).toEqual(["Later", "Due"]);

    const { output, exitCode } = await restore({ argv: ["--leave-changed"] });

    expect(exitCode, output).toBeUndefined();
    expect(countHeadingCells(fake)).toEqual(["Later", ""]);
    expect(output).toContain(
      `${leftSection}\n  ${countLabel}, group heading 1`,
    );
  });
});

import { Val } from "@byronbroughten/utils/val";
import {
  afterEach,
  beforeEach,
  describe,
  expect,
  it,
  onTestFinished,
  vi,
} from "vitest";

import type { PendingAlterations } from "../01_SpreadsheetSchema/configReaders/intendedState.ts";
import type { ColumnConfigStored } from "../01_SpreadsheetSchema/configReaders/makeConfigs.ts";
import { expectedSheetLayout } from "../testSupport/expectedSheetLayout.ts";
import { stubLogger } from "../testSupport/fakeAppsScriptGlobals.ts";
import {
  type FakeCell,
  type FakeSheetsService,
  stubSheetsService,
} from "../testSupport/fakeSheetsService.ts";
import {
  emittedItemColumn,
  itemColumns,
  itemGid,
  itemSheet,
  runItem,
  seedFixture,
} from "./syncCoordinatorTestSupport.ts";

beforeEach(() => {
  stubLogger();
});

afterEach(() => {
  vi.restoreAllMocks();
});

const itemColumnNames = Object.keys(itemColumns);
const countColIndex = itemColumnNames.indexOf("requiredCount");
const idColIndex = itemColumnNames.indexOf("id");

function itemRow(grid: FakeSheetsService["grid"], sheetRowIndex: number) {
  const row = grid.sheet(itemGid).values()[sheetRowIndex] ?? [];
  return (colIndex: number): FakeCell =>
    row[expectedSheetLayout.startTableColIndex + colIndex] ?? null;
}

function countHeading(alteration: {
  groupHeading1?: string;
  groupHeading2?: string;
}): PendingAlterations {
  return { tables: { item: { columns: { requiredCount: alteration } } } };
}

// Every Item cell but the one a heading goes in, so a test can show nothing else moved.
function itemCellsBesides(
  grid: FakeSheetsService["grid"],
  sheetRowIndex: number,
): FakeCell[][] {
  return grid
    .sheet(itemGid)
    .values()
    .map((row, rowIndex) =>
      row.filter(
        (_, colIndex) =>
          rowIndex !== sheetRowIndex ||
          colIndex !== expectedSheetLayout.startTableColIndex + countColIndex,
      ),
    );
}

describe("SyncCoordinator group headings on an existing column", () => {
  it("sends a level-1 group heading into the column's head cell, and the configs carry it", () => {
    const { grid } = seedFixture();
    const untouched = itemCellsBesides(
      grid,
      expectedSheetLayout.groupHeading1RowIndex,
    );

    const { result, files } = runItem({
      isSending: true,
      alterations: countHeading({ groupHeading1: "Counts" }),
    });

    expect(
      itemRow(grid, expectedSheetLayout.groupHeading1RowIndex)(countColIndex),
    ).toBe("Counts");
    expect(
      itemCellsBesides(grid, expectedSheetLayout.groupHeading1RowIndex),
    ).toEqual(untouched);
    expect(
      emittedItemColumn(Val.assert(files, "emitted files"), "requiredCount"),
    ).toContain('"groupHeading1": "Counts"');
    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      landed: [
        {
          kind: "send",
          subject: {
            table: "item",
            column: "requiredCount",
            path: "groupHeading1",
          },
          what: "set to Counts",
        },
      ],
      didntLand: [],
    });
  });

  it("sends a level-2 group heading into the action-row cell, and the configs carry it", () => {
    const { grid } = seedFixture();
    const untouched = itemCellsBesides(
      grid,
      expectedSheetLayout.actionRowIndex,
    );

    const { result, files } = runItem({
      isSending: true,
      alterations: countHeading({ groupHeading2: "Counts" }),
    });

    expect(
      itemRow(grid, expectedSheetLayout.actionRowIndex)(countColIndex),
    ).toBe("Counts");
    expect(itemCellsBesides(grid, expectedSheetLayout.actionRowIndex)).toEqual(
      untouched,
    );
    expect(
      emittedItemColumn(Val.assert(files, "emitted files"), "requiredCount"),
    ).toContain('"actionRowCell": {"kind":"groupHeading2","text":"Counts"}');
    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      landed: [
        {
          kind: "send",
          subject: {
            table: "item",
            column: "requiredCount",
            path: "groupHeading2",
          },
          what: "set to Counts",
        },
      ],
      didntLand: [],
    });
  });

  it("lists each heading as a plan line on a dry run, and writes nothing", () => {
    const { grid, batchUpdateCount } = seedFixture();

    const { result } = runItem({
      isSending: false,
      alterations: countHeading({
        groupHeading1: "Counts",
        groupHeading2: "Due",
      }),
    });

    expect(batchUpdateCount()).toBe(0);
    expect(
      itemRow(grid, expectedSheetLayout.groupHeading1RowIndex)(countColIndex),
    ).toBeNull();
    expect(result.plan).toEqual([
      {
        subject: {
          table: "item",
          column: "requiredCount",
          path: "groupHeading1",
        },
        what: "set to Counts",
        effects: [],
      },
      {
        subject: {
          table: "item",
          column: "requiredCount",
          path: "groupHeading2",
        },
        what: "set to Due",
        effects: [],
      },
    ]);
  });

  it("refuses a level-2 group heading on a column whose action-row cell holds a checkbox, before reading, and sends nothing", () => {
    const { grid, batchUpdateCount, getByDataFilterCalls } = seedFixture();

    const { result } = runItem({
      isSending: true,
      alterations: {
        tables: { item: { columns: { id: { groupHeading2: "Keys" } } } },
      },
    });

    expect(result).toMatchObject({
      outcome: { kind: "refused" },
      refusals: [
        {
          kind: "actionRowCellTaken",
          table: "item",
          column: "id",
          path: "id.groupHeading2",
        },
      ],
    });
    expect(batchUpdateCount()).toBe(0);
    expect(getByDataFilterCalls).toEqual([]);
    expect(itemRow(grid, expectedSheetLayout.actionRowIndex)(idColIndex)).toBe(
      false,
    );
  });

  it("stops a level-2 group heading over a checkbox a person put where the configs record a blank cell", () => {
    const { grid, batchUpdateCount } = seedFixture({
      item: { actionRowCells: { id: false, requiredCount: false } },
    });

    const { result } = runItem({
      isSending: true,
      alterations: countHeading({ groupHeading2: "Due" }),
    });

    expect(batchUpdateCount()).toBe(0);
    expect(
      itemRow(grid, expectedSheetLayout.actionRowIndex)(countColIndex),
    ).toBe(false);
    expect(result).toMatchObject({
      outcome: { kind: "stopped" },
      stops: [
        {
          kind: "conflict",
          subject: {
            table: "item",
            column: "requiredCount",
            path: "groupHeading2",
          },
          label: "both changed",
          agreed: "",
          live: "(checkbox)",
        },
      ],
    });
  });

  it("meets a level-1 group heading the configs and the sheet already hold, sending nothing for it", () => {
    recordCountHeadings({ groupHeading1: "Counts" });
    const sheet = itemSheet();
    const headingRowIndex = expectedSheetLayout.groupHeading1RowIndex;
    const headingColIndex =
      expectedSheetLayout.startTableColIndex + countColIndex;
    const rows = Array.from(
      { length: Math.max(sheet.rows?.length ?? 0, headingRowIndex + 1) },
      (_, rowIndex) => {
        const row = [...(sheet.rows?.[rowIndex] ?? [])];
        if (rowIndex === headingRowIndex) row[headingColIndex] = "Counts";
        return row;
      },
    );
    const { batchUpdateCount } = stubSheetsService({
      sheets: [{ ...sheet, rows }],
    });

    const { result } = runItem({
      isSending: true,
      alterations: countHeading({ groupHeading1: "Counts" }),
    });

    expect(batchUpdateCount()).toBe(0);
    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      plan: [],
      landed: [],
      alreadyMet: [
        {
          subject: {
            table: "item",
            column: "requiredCount",
            path: "groupHeading1",
          },
          what: "already Counts",
        },
      ],
    });
  });

  it("meets a level-2 group heading the configs and the sheet already hold, sending nothing for it", () => {
    recordCountHeadings({
      actionRowCell: { kind: "groupHeading2", text: "Due" },
    });
    const { grid, batchUpdateCount } = seedFixture({
      item: { actionRowCells: { id: false, requiredCount: "Due" } },
    });

    const { result } = runItem({
      isSending: true,
      alterations: countHeading({ groupHeading2: "Due" }),
    });

    expect(batchUpdateCount()).toBe(0);
    expect(
      itemRow(grid, expectedSheetLayout.actionRowIndex)(countColIndex),
    ).toBe("Due");
    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      plan: [],
      landed: [],
      alreadyMet: [
        {
          subject: {
            table: "item",
            column: "requiredCount",
            path: "groupHeading2",
          },
          what: "already Due",
        },
      ],
    });
  });
});

// The previous configs recording requiredCount's headings for one test; the installed entry is restored after it.
function recordCountHeadings(
  headings: Pick<ColumnConfigStored, "groupHeading1" | "actionRowCell">,
): void {
  const { groupHeading1, actionRowCell } = itemColumns.requiredCount;
  onTestFinished(() => {
    Object.assign(itemColumns.requiredCount, { groupHeading1, actionRowCell });
  });
  Object.assign(itemColumns.requiredCount, headings);
}

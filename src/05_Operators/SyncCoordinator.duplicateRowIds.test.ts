import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { type PendingAlterations } from "../01_SpreadsheetSchema/configReaders/intendedState.ts";
import type { SyncRunResult } from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import { expectedSheetLayout } from "../testSupport/expectedSheetLayout.ts";
import { stubLogger } from "../testSupport/fakeAppsScriptGlobals.ts";
import {
  type FakeSheetProperties,
  type FakeSheetsService,
} from "../testSupport/fakeSheetsService.ts";
import { fakeTableSheet } from "../testSupport/fakeSheetsService/fakeTableSheet.ts";
import { SyncCoordinator } from "./SyncCoordinator.ts";
import {
  columnsByHeader,
  frame,
  itemColumns,
  itemGid,
  itemRowId,
  notesGid,
  optionalNoteAlteration,
  previousItemMap,
  runItem,
  seedFixture,
} from "./syncCoordinatorTestSupport.ts";

beforeEach(() => {
  stubLogger();
});

afterEach(() => {
  vi.restoreAllMocks();
});

const idColIndex = Object.keys(itemColumns).indexOf("id");
const { topDataRowIndex, startTableColIndex } = expectedSheetLayout;

const itemDuplicates = {
  kind: "duplicateRowIds",
  table: "item",
  shared: [
    {
      rowId: itemRowId,
      sheetRows: [topDataRowIndex + 1, topDataRowIndex + 2],
    },
  ],
};

const bodyRowsWithDuplicates = [{ id: itemRowId }, { id: itemRowId }, {}];

function seedDuplicates(): FakeSheetsService {
  return seedFixture({ item: { bodyRows: bodyRowsWithDuplicates } });
}

function itemIds(grid: FakeSheetsService["grid"]): unknown[] {
  return [0, 1, 2].map(
    (rowIndex) =>
      grid.sheet(itemGid).values()[topDataRowIndex + rowIndex]?.[
        startTableColIndex + idColIndex
      ] ?? "",
  );
}

function duplicateNotices(result: SyncRunResult): unknown[] {
  return result.notices.filter(({ kind }) => kind === "duplicateRowIds");
}

const touchingAlterations: [string, PendingAlterations][] = [
  [
    "one of its columns",
    { tables: { item: { columns: { optionalNote: { isDeleted: true } } } } },
  ],
  ["the Table", { tables: { item: { isDeleted: true } } }],
  ["its tab", { tabs: { item: { isDeleted: true } } }],
];

describe("SyncCoordinator.run duplicate row IDs on a Table it touches", () => {
  describe.each(touchingAlterations)("deleting %s", (_, alterations) => {
    it.each([true, false])(
      "stops before any write when isSending is %s, naming the Table, the ID and its sheet rows",
      (isSending) => {
        const { grid } = seedDuplicates();
        const before = grid
          .sheet(itemGid)
          .values()
          .map((row) => [...row]);

        const { result } = runItem({ isSending, alterations });

        expect(result.outcome.kind).toBe("stopped");
        expect(result.stops).toEqual([itemDuplicates]);
        expect(duplicateNotices(result)).toEqual([]);
        expect(grid.sheet(itemGid).values()).toEqual(before);
        expect(itemIds(grid)).toEqual([itemRowId, itemRowId, ""]);
      },
    );
  });

  it("names only IDs two or more rows share, in a stop that counts no blank as one", () => {
    const thirdId = "r:itm:third00";
    seedFixture({
      item: {
        bodyRows: [
          { id: itemRowId },
          {},
          { id: thirdId },
          {},
          { id: thirdId },
          { id: "r:itm:single0" },
          { id: thirdId },
        ],
      },
    });

    const { result } = runItem({
      isSending: true,
      alterations: { tables: { item: { isDeleted: true } } },
    });

    expect(result.stops).toEqual([
      {
        kind: "duplicateRowIds",
        table: "item",
        shared: [
          {
            rowId: thirdId,
            sheetRows: [3, 5, 7].map((row) => topDataRowIndex + row),
          },
        ],
      },
    ]);
  });
});

describe("SyncCoordinator.run duplicate row IDs on a Table it doesn't touch", () => {
  it("fills the blank on a send and gives the notice", () => {
    const { grid } = seedDuplicates();

    const { result } = runItem({ isSending: true });

    expect(result).toMatchObject({ outcome: { kind: "sent" }, stops: [] });
    expect(duplicateNotices(result)).toEqual([itemDuplicates]);
    expect(itemIds(grid)).toEqual([
      itemRowId,
      itemRowId,
      expect.stringMatching(/^r:itm:.{7}$/),
    ]);
  });

  it("plans the blank's fill on a bare run and gives the notice", () => {
    seedDuplicates();

    const { result } = runItem({ isSending: false });

    expect(result.stops).toEqual([]);
    expect(result.plan).toMatchObject([{ what: "fill 1 blank ID" }]);
    expect(duplicateNotices(result)).toEqual([itemDuplicates]);
  });

  it("lands a change that deletes nothing of the Table's, with the notice", () => {
    seedDuplicates();

    const { result } = runItem({
      isSending: true,
      alterations: optionalNoteAlteration,
    });

    expect(result).toMatchObject({ outcome: { kind: "sent" }, stops: [] });
    expect(duplicateNotices(result)).toEqual([itemDuplicates]);
  });
});

describe("SyncCoordinator.run with no duplicate row IDs on an API-access Table", () => {
  const notesId = "r:dnt:shared1";

  function notesWithDuplicates(): FakeSheetProperties {
    return fakeTableSheet.build({
      sheetId: notesGid,
      title: "Notes",
      tableId: "notes",
      name: "Desk Notes",
      columnConfigs: columnsByHeader({ headers: ["ID", "Note"] }),
      columnNames: ["ID", "Note"],
      bodyRows: [{ ID: notesId }, { ID: notesId }],
    });
  }

  it("neither stops nor warns on blank IDs, however many", () => {
    seedFixture({ item: { bodyRows: [{}, {}, {}] } });

    const { result } = runItem({
      isSending: true,
      alterations: {
        tables: { item: { columns: { optionalNote: { isDeleted: true } } } },
      },
    });

    expect(result.stops).toEqual([]);
    expect(duplicateNotices(result)).toEqual([]);
  });

  it("neither stops nor warns on duplicates on a Table without API access", () => {
    seedFixture({ extraSheets: [notesWithDuplicates()] });

    const { result } = runItem({ isSending: false });

    expect(result.stops).toEqual([]);
    expect(duplicateNotices(result)).toEqual([]);
  });

  it("warns on duplicates on a Table granted API access in the same run", () => {
    seedFixture({ extraSheets: [notesWithDuplicates()] });
    const previousIdNameMap = previousItemMap();
    previousIdNameMap.tables.notes = { name: "deskNotes", sheetGid: notesGid };
    previousIdNameMap.tabs[String(notesGid)] = {
      name: "notes",
      title: "Notes",
      tableIds: ["notes"],
    };

    const { result } = SyncCoordinator.init().run({
      isSending: false,
      intendedState: {
        alterations: {
          tables: { deskNotes: { hasApiAccess: true } },
        } as PendingAlterations,
      },
      previousIdNameMap,
      forcedTraits: [],
      frame,
    });

    expect(duplicateNotices(result)).toEqual([
      {
        kind: "duplicateRowIds",
        table: "deskNotes",
        shared: [
          {
            rowId: notesId,
            sheetRows: [topDataRowIndex + 1, topDataRowIndex + 2],
          },
        ],
      },
    ]);
  });
});

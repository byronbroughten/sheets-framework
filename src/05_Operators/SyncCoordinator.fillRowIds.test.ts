import { Val } from "@byronbroughten/utils/val";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { type PendingAlterations } from "../01_SpreadsheetSchema/configReaders/intendedState.ts";
import { expectedSheetLayout } from "../testSupport/expectedSheetLayout.ts";
import { stubLogger } from "../testSupport/fakeAppsScriptGlobals.ts";
import {
  type FakeCell,
  type FakeSheetsService,
} from "../testSupport/fakeSheetsService.ts";
import { fakeTableSheet } from "../testSupport/fakeSheetsService/fakeTableSheet.ts";
import { SyncCoordinator } from "./SyncCoordinator.ts";
import {
  columnsByHeader,
  emittedItemColumn,
  frame,
  itemColumns,
  itemGid,
  itemRowId,
  noteColIndex,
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

describe("SyncCoordinator.run Fill Row IDs", () => {
  const itemColumnNames = Object.keys(itemColumns);
  const idColIndex = itemColumnNames.indexOf("id");

  function itemCell(grid: FakeSheetsService["grid"], sheetRowIndex: number) {
    const row = grid.sheet(itemGid).values()[sheetRowIndex] ?? [];
    return (colIndex: number): FakeCell | undefined =>
      row[expectedSheetLayout.startTableColIndex + colIndex];
  }

  it("fills each blank ID cell on a send with nothing else to send, listing every filled ID, and writes no other body cell", () => {
    const { grid, batchUpdateCount } = seedFixture({
      item: {
        bodyRows: [
          { id: itemRowId, optionalNote: "kept" },
          { optionalNote: "blank ID" },
        ],
      },
    });

    const { result } = runItem({ isSending: true });

    const filled = itemCell(grid, expectedSheetLayout.topDataRowIndex + 1);
    const filledId = String(filled(idColIndex));
    expect(filledId).toMatch(/^r:itm:.{7}$/);
    expect(filled(noteColIndex)).toBe("blank ID");
    expect(
      itemCell(grid, expectedSheetLayout.topDataRowIndex)(idColIndex),
    ).toBe(itemRowId);
    expect(batchUpdateCount()).toBe(1);
    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      plan: [
        {
          subject: { table: "item", column: "id" },
          what: `fill 1 blank ID: ${filledId}`,
        },
      ],
      landed: [
        {
          kind: "send",
          subject: { table: "item", column: "id" },
          what: `fill 1 blank ID: ${filledId}`,
        },
      ],
    });
  });

  it("fills the blank IDs in the first flush beside the send's other changes, making no flush after the regen", () => {
    const { grid, batchUpdateCount } = seedFixture({
      item: {
        actionRowCells: {},
        bodyRows: [
          { optionalNote: "blank ID" },
          { id: itemRowId, optionalNote: "kept" },
        ],
      },
    });

    const { result } = runItem({
      isSending: true,
      alterations: optionalNoteAlteration,
    });

    expect(itemCell(grid, expectedSheetLayout.actionRowIndex)(idColIndex)).toBe(
      false,
    );
    expect(
      String(itemCell(grid, expectedSheetLayout.topDataRowIndex)(idColIndex)),
    ).toMatch(/^r:itm:.{7}$/);
    expect(
      itemCell(grid, expectedSheetLayout.topDataRowIndex + 1)(idColIndex),
    ).toBe(itemRowId);
    expect(batchUpdateCount()).toBe(1);
    expect(result.outcome).toEqual({
      kind: "sent",
      summary: "1 alteration landed; 2 Fill Row IDs sends",
    });
  });

  it("fills the blank IDs of a Table granted API access in the same send, keeping its existing ID", () => {
    const keptId = "r:dnt:kept123";
    const { grid } = seedFixture({
      extraSheets: [
        fakeTableSheet.build({
          sheetId: notesGid,
          title: "Notes",
          tableId: "notes",
          name: "Desk Notes",
          columnConfigs: columnsByHeader({ headers: ["ID", "Note"] }),
          columnNames: ["ID", "Note"],
          bodyRows: [{ Note: "blank ID" }, { ID: keptId }],
        }),
      ],
    });
    const previousIdNameMap = previousItemMap();
    previousIdNameMap.tables.notes = { name: "deskNotes", sheetGid: notesGid };
    previousIdNameMap.tabs[String(notesGid)] = {
      name: "notes",
      title: "Notes",
      tableIds: ["notes"],
    };

    SyncCoordinator.init().run({
      isSending: true,
      intendedState: {
        alterations: {
          tables: { deskNotes: { hasApiAccess: true } },
        } as PendingAlterations,
      },
      previousIdNameMap,
      forcedTraits: [],
      frame,
    });

    const notesIds = grid
      .sheet(notesGid)
      .values()
      .slice(expectedSheetLayout.topDataRowIndex)
      .map((row) => row[expectedSheetLayout.startTableColIndex]);
    expect(String(notesIds[0])).toMatch(/^r:dnt:.{7}$/);
    expect(notesIds[1]).toBe(keptId);
  });

  it("doesn't count a Row-ID-only send over an already-empty alterations.ts as emptying it", () => {
    seedFixture({
      item: { bodyRows: [{ optionalNote: "blank ID" }] },
    });

    const { result } = runItem({ isSending: true });

    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      landed: [{ kind: "send", subject: { table: "item", column: "id" } }],
      hasEmptiedAlterations: false,
    });
  });

  it("lists the blank IDs in a dry run's plan and fills none", () => {
    const { grid, batchUpdateCount } = seedFixture({
      item: { bodyRows: [{}, {}] },
    });

    const { result } = runItem({ isSending: false });

    expect(batchUpdateCount()).toBe(0);
    expect(
      itemCell(grid, expectedSheetLayout.topDataRowIndex)(idColIndex) ?? null,
    ).toBeNull();
    expect(result.plan).toEqual([
      {
        subject: { table: "item", column: "id" },
        what: "fill 2 blank IDs",
        effects: [],
      },
    ]);
  });

  it("sends a Fill Row IDs checkbox into the empty action-row cell above ID, listed in the plan, and the configs take it", () => {
    const { grid } = seedFixture({ item: { actionRowCells: {} } });

    const { result, files } = runItem({ isSending: true });

    expect(itemCell(grid, expectedSheetLayout.actionRowIndex)(idColIndex)).toBe(
      false,
    );
    expect(
      emittedItemColumn(Val.assert(files, "emitted files"), "id"),
    ).toContain('"actionRowCell": {"kind":"checkbox"}');
    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      plan: [
        {
          subject: { table: "item", column: "id" },
          what: "add the Fill Row IDs checkbox",
        },
      ],
    });
  });

  it("leaves an action-row cell holding text alone, with no conflict and no stop", () => {
    const { grid } = seedFixture({
      item: { actionRowCells: { id: "Keys" } },
    });

    const { result } = runItem({ isSending: true });

    expect(itemCell(grid, expectedSheetLayout.actionRowIndex)(idColIndex)).toBe(
      "Keys",
    );
    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      stops: [],
      plan: [],
    });
  });

  it("gives a Table whose ID is its first column the idFirst notice", () => {
    seedFixture({
      item: {
        columnNames: [
          "id",
          ...itemColumnNames.filter((columnName) => columnName !== "id"),
        ],
      },
    });

    const { result } = runItem({ isSending: false });

    expect(result.notices).toEqual([{ kind: "idFirst", table: "item" }]);
  });

  it("gives no notice when ID isn't the first column", () => {
    seedFixture();

    const { result } = runItem({ isSending: false });

    expect(idColIndex).toBeGreaterThan(0);
    expect(result.notices).toEqual([]);
  });
});

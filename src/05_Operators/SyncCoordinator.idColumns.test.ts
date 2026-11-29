import { Val } from "@byronbroughten/utils/val";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { type IdNameMapGeneric } from "../01_SpreadsheetSchema/configReaders/idNameMapTypes.ts";
import { type PendingAlterations } from "../01_SpreadsheetSchema/configReaders/intendedState.ts";
import { expectedSheetLayout } from "../testSupport/expectedSheetLayout.ts";
import { stubLogger } from "../testSupport/fakeAppsScriptGlobals.ts";
import { type FakeSheetProperties } from "../testSupport/fakeSheetsService.ts";
import { fakeTableSheet } from "../testSupport/fakeSheetsService/fakeTableSheet.ts";
import { SyncCoordinator, type SyncRun } from "./SyncCoordinator.ts";
import {
  columnsByHeader,
  frame,
  itemColumns,
  itemGid,
  itemRowId,
  notesGid,
  previousItemMap,
  runItem,
  type RunOptions,
  runWithNoAlterations,
  seedFixture,
} from "./syncCoordinatorTestSupport.ts";

beforeEach(() => {
  stubLogger();
});

afterEach(() => {
  vi.restoreAllMocks();
});

describe("SyncCoordinator.run ID columns", () => {
  const idSheetColIndex = expectedSheetLayout.startTableColIndex + 1;

  function notesSheet(bodyRows = [{}, {}]): FakeSheetProperties {
    return fakeTableSheet.build({
      sheetId: notesGid,
      title: "Notes",
      tableId: "notes",
      name: "Desk Notes",
      columnConfigs: columnsByHeader(["Note", "Owner"]),
      columnNames: ["Note", "Owner"],
      bodyRows,
    });
  }

  // The previous map holds Desk Notes with no columns: it has no API access.
  function previousMapWithNotes(): IdNameMapGeneric {
    const map = previousItemMap();
    map.tables.notes = { name: "deskNotes", sheetGid: notesGid };
    map.tabs[String(notesGid)] = {
      name: "notes",
      title: "Notes",
      tableIds: ["notes"],
    };
    return map;
  }

  function runNotes({ isSending, alterations = {} }: RunOptions): SyncRun {
    return SyncCoordinator.init().run({
      isSending,
      intendedState: { alterations },
      previousIdNameMap: previousMapWithNotes(),
      forcedTraits: [],
      frame,
    });
  }

  const grant: PendingAlterations = {
    tables: { deskNotes: { letApiAccess: true } },
  } as PendingAlterations;

  function notesRow(
    service: ReturnType<typeof seedFixture>,
    sheetRowIndex: number,
  ): unknown[] {
    return (service.grid.sheet(notesGid).values()[sheetRowIndex] ?? []).slice(
      expectedSheetLayout.startTableColIndex,
    );
  }

  describe("granting API access to a Table with no ID column", () => {
    it("plans an ID column in second place with its checkbox on a dry run, writing nothing", () => {
      const service = seedFixture({ extraSheets: [notesSheet()] });

      const { result } = runNotes({ isSending: false, alterations: grant });

      expect(service.batchUpdateCount()).toBe(0);
      expect(result.plan).toContainEqual({
        subject: { table: "deskNotes", column: "id" },
        what: "add an ID column in second place, with its Fill Row IDs checkbox, filling 2 row IDs, and hide its sheet column",
        effects: [],
      });
    });

    it("leaves the ID column in second place on a send, filled, with its checkbox and its sheet column hidden", () => {
      const service = seedFixture({ extraSheets: [notesSheet()] });

      const { result } = runNotes({ isSending: true, alterations: grant });

      const { tableHeaderRowIndex, actionRowIndex, topDataRowIndex } =
        expectedSheetLayout;
      expect(notesRow(service, tableHeaderRowIndex)).toEqual([
        "Note",
        "ID",
        "Owner",
      ]);
      expect(notesRow(service, actionRowIndex)[1]).toBe(false);
      const rowIds = [topDataRowIndex, topDataRowIndex + 1].map((rowIndex) =>
        String(notesRow(service, rowIndex)[1]),
      );
      for (const rowId of rowIds) expect(rowId).toMatch(/^r:dnt:.{7}$/);
      expect(new Set(rowIds).size).toBe(2);
      expect(service.grid.sheet(notesGid).hiddenColumnIndexes).toEqual([
        idSheetColIndex,
      ]);
      expect(result).toMatchObject({ outcome: { kind: "sent" } });
    });

    it("leaves the sheet column shown when another Table's range holds it, and the plan says so", () => {
      const below = fakeTableSheet.build({
        sheetId: notesGid,
        title: "Notes",
        tableId: "below",
        name: "Below",
        columnConfigs: columnsByHeader(["Entry", "Amount"]),
        columnNames: ["Entry", "Amount"],
        bodyRows: [{ Entry: "kept", Amount: 1 }],
        startRowIndex: expectedSheetLayout.tableHeaderRowIndex + 6,
      });
      const service = seedFixture({
        extraSheets: [stacked(notesSheet(), below)],
      });

      const { result } = runNotes({ isSending: true, alterations: grant });

      expect(
        notesRow(service, expectedSheetLayout.tableHeaderRowIndex),
      ).toEqual(["Note", "ID", "Owner"]);
      expect(service.grid.sheet(notesGid).hiddenColumnIndexes).toEqual([]);
      expect(result).toMatchObject({
        landed: expect.arrayContaining([
          expect.objectContaining({
            subject: { table: "deskNotes", column: "id" },
            what: expect.stringMatching(
              /, leaving its sheet column shown, since Below shares it$/,
            ),
          }),
        ]),
      });
    });
  });

  describe("an API-access Table with no ID column", () => {
    const widgetGid = 888101;
    // A Table ID the previous configs hold with no ID column.
    const widgetTableId = "log";

    function widgetSheet(): FakeSheetProperties {
      return fakeTableSheet.build({
        sheetId: widgetGid,
        title: "Widget",
        tableId: widgetTableId,
        name: "Widget",
        columnConfigs: columnsByHeader(["Name", "Notes"]),
        columnNames: ["Name", "Notes"],
        bodyRows: [{ Name: "one" }],
      });
    }

    it("gets one on a send, in second place and hidden, and the regenerated configs give it the ID column", () => {
      const service = seedFixture({ extraSheets: [widgetSheet()] });

      const { result, files } = runWithNoAlterations();

      const header = (
        service.grid.sheet(widgetGid).values()[
          expectedSheetLayout.tableHeaderRowIndex
        ] ?? []
      ).slice(expectedSheetLayout.startTableColIndex);
      expect(header).toEqual(["Name", "ID", "Notes"]);
      expect(service.grid.sheet(widgetGid).hiddenColumnIndexes).toEqual([
        idSheetColIndex,
      ]);
      const emitted = Val.assert(files, "emitted files");
      expect(emitted.tableConfigs).toMatch(
        /"widget": \{[^}]*"hasIdColumn": true/,
      );
      expect(emitted.columnConfigs).toMatch(/"widget": \{[^]*?"id": /);
      expect(result.notices).not.toContainEqual(
        expect.objectContaining({ kind: "idColumnReplaced" }),
      );
    });

    it("adds no ID column again on a later send, so one a person unhid stays shown", () => {
      const service = seedFixture({ extraSheets: [widgetSheet()] });
      runWithNoAlterations();
      // A person unhides it.
      service.sheets.Spreadsheets.batchUpdate(
        {
          requests: [
            {
              updateDimensionProperties: {
                range: {
                  sheetId: widgetGid,
                  dimension: "COLUMNS",
                  startIndex: idSheetColIndex,
                  endIndex: idSheetColIndex + 1,
                },
                properties: { hiddenByUser: false },
                fields: "hiddenByUser",
              },
            },
          ],
        },
        "spreadsheet",
      );
      const batchesBefore = service.batchUpdateCount();

      const { result } = runWithNoAlterations();

      expect(service.grid.sheet(widgetGid).hiddenColumnIndexes).toEqual([]);
      expect(service.batchUpdateCount()).toBe(batchesBefore);
      expect(result.plan).toEqual([]);
    });
  });

  describe("an ID column a person deleted", () => {
    const itemColumnNames = Object.keys(itemColumns).filter(
      (columnName) => columnName !== "id",
    );

    it("is added again on the next send with new row IDs, and the report says the old ones are gone", () => {
      const service = seedFixture({
        item: {
          columnNames: itemColumnNames,
          bodyRows: [{ optionalNote: "kept" }],
          actionRowCells: {},
        },
      });

      const { result } = runItem({ isSending: true });

      const itemRows = service.grid.sheet(itemGid).values();
      const idCell = (sheetRowIndex: number): unknown =>
        itemRows[sheetRowIndex]?.[idSheetColIndex];
      expect(idCell(expectedSheetLayout.tableHeaderRowIndex)).toBe("ID");
      expect(String(idCell(expectedSheetLayout.topDataRowIndex))).toMatch(
        /^r:itm:.{7}$/,
      );
      expect(idCell(expectedSheetLayout.topDataRowIndex)).not.toBe(itemRowId);
      expect(result.notices).toContainEqual({
        kind: "idColumnReplaced",
        table: "item",
      });
    });
  });
});

describe("SyncCoordinator.run an entry on the ID column", () => {
  const deleteId: PendingAlterations = {
    tables: { item: { columns: { id: { deleted: true } } } },
  };

  it("refuses deleting it before any read, naming it", () => {
    const service = seedFixture();

    const { result, files } = runItem({
      isSending: true,
      alterations: deleteId,
    });

    expect(files).toBeUndefined();
    expect(service.getCalls).toEqual([]);
    expect(result).toMatchObject({
      outcome: { kind: "refused" },
      refusals: [{ kind: "idColumn", table: "item", path: "id.deleted" }],
    });
  });

  it("plans it beside a revoke of the Table's API access", () => {
    seedFixture();

    const { result } = runItem({
      isSending: false,
      alterations: {
        tables: {
          item: { letApiAccess: false, columns: { id: { deleted: true } } },
        },
      } as PendingAlterations,
    });

    expect(result).toMatchObject({ outcome: { kind: "ready" }, refusals: [] });
    expect(result.plan).toContainEqual(
      expect.objectContaining({
        subject: { table: "item", column: "id", path: "deleted" },
      }),
    );
  });

  it("sends it beside a revoke of the Table's API access, deleting the column", () => {
    const service = seedFixture();
    const headerRow = (): unknown[] =>
      service.grid.sheet(itemGid).values()[
        expectedSheetLayout.tableHeaderRowIndex
      ] ?? [];
    expect(headerRow()).toContain("ID");

    const { result } = runItem({
      isSending: true,
      alterations: {
        tables: {
          item: { letApiAccess: false, columns: { id: { deleted: true } } },
        },
      } as PendingAlterations,
    });

    expect(result).toMatchObject({ outcome: { kind: "sent" } });
    expect(headerRow()).not.toContain("ID");
  });
});

// Two Tables on one tab, each built alone; neither holds a cell of the other.
function stacked(
  upper: FakeSheetProperties,
  lower: FakeSheetProperties,
): FakeSheetProperties {
  const upperRows = upper.rows ?? [];
  const lowerRows = lower.rows ?? [];
  const rows = Array.from(
    { length: Math.max(upperRows.length, lowerRows.length) },
    (_, rowIndex) => {
      const upperRow = upperRows[rowIndex] ?? [];
      const lowerRow = lowerRows[rowIndex] ?? [];
      return Array.from(
        { length: Math.max(upperRow.length, lowerRow.length) },
        (__, colIndex) => upperRow[colIndex] ?? lowerRow[colIndex] ?? null,
      );
    },
  );
  return {
    ...upper,
    rows,
    tables: [...(upper.tables ?? []), ...(lower.tables ?? [])],
  };
}

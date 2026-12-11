import { Val } from "@byronbroughten/utils/val";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { installedConfigs } from "../01_SpreadsheetSchema/configReaders/configRegister.ts";
import { type IdNameMapGeneric } from "../01_SpreadsheetSchema/configReaders/idNameMapTypes.ts";
import { type PendingAlterations } from "../01_SpreadsheetSchema/configReaders/intendedState.ts";
import { type WideAlterations } from "../01_SpreadsheetSchema/configReaders/SyncPlanner/wideAlterations.ts";
import {
  anchorTableOf,
  tablesArePaired,
} from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import {
  layoutGid,
  layoutSheet,
} from "../02_SpreadsheetRaw/spreadsheetRawTestSupport.ts";
import { expectedSheetLayout } from "../testSupport/expectedSheetLayout.ts";
import { stubLogger } from "../testSupport/fakeAppsScriptGlobals.ts";
import {
  type FakeSheetsService,
  stubSheetsService,
} from "../testSupport/fakeSheetsService.ts";
import { fakeTableSheet } from "../testSupport/fakeSheetsService/fakeTableSheet.ts";
import { parseIdNameMapFileSource } from "./parseIdNameMapFileSource.ts";
import { SyncCoordinator, type SyncRun } from "./SyncCoordinator.ts";
import {
  columnsByHeader,
  frame,
  itemColumns,
  itemGid,
  itemSheet,
  logSheet,
  previousItemAndLogMap,
  previousLayoutMap,
  runLayout,
  withTablesOf,
} from "./syncCoordinatorTestSupport.ts";

beforeEach(() => {
  stubLogger();
});

afterEach(() => {
  vi.restoreAllMocks();
});

const pairRight = {
  tables: { layoutRight: { anchorTable: "layoutLeft" } },
} as PendingAlterations;

const pairingLine = {
  subject: { table: "layoutRight", path: "anchorTable" },
  what: "set to layoutLeft",
};

const recordedPairing =
  /"layoutRight": \{[^}]*"anchorTableId": "layoutLeft" \}/;

// The previous configs as a send that paired layoutRight with layoutLeft left them.
function recordRightsPairing(): void {
  const { tableConfigs } = installedConfigs();
  // Read before the spy goes on, which would answer the spread.
  const { layoutRight } = tableConfigs;
  vi.spyOn(tableConfigs, "layoutRight", "get").mockReturnValue({
    ...layoutRight,
    anchorTableId: "layoutLeft",
  } as typeof layoutRight);
}

function dryRunLayout(alterations: PendingAlterations = {}): SyncRun {
  return SyncCoordinator.init().run({
    isSending: false,
    intendedState: { alterations },
    previousIdNameMap: previousLayoutMap(),
    forcedTraits: [],
    frame,
  });
}

describe("SyncCoordinator.run pairs a companion Table with its anchor Table", () => {
  it("records the pairing on the companion's Table config on a send, naming its anchor, and empties the alteration", () => {
    const { grid } = stubSheetsService({ sheets: [layoutSheet()] });

    const { result, files } = runLayout(pairRight);

    const emitted = Val.assert(files, "emitted files");
    expect(emitted.tableConfigs).toMatch(recordedPairing);
    expect(emitted.tableConfigs).not.toMatch(
      /"layoutLeft": \{[^}]*"anchorTableId"/,
    );
    expect(emitted.alterations).toContain("makePendingAlterations({})");
    // The pairing writes nothing to the sheet: its body cells are all still there.
    const cells = grid.sheet(layoutGid).values().flat();
    for (const entry of ["Left one", "Right one", "Right two"]) {
      expect(cells).toContain(entry);
    }
    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      refusals: [],
      landed: expect.arrayContaining([{ kind: "send", ...pairingLine }]),
    });
  });

  it("plans the pairing on a dry run, writing nothing and leaving the configs without it", () => {
    const { grid, batchUpdateCount } = stubSheetsService({
      sheets: [layoutSheet()],
    });
    const before = grid.sheet(layoutGid).values();

    const { result, files } = dryRunLayout(pairRight);

    expect(batchUpdateCount()).toBe(0);
    expect(grid.sheet(layoutGid).values()).toEqual(before);
    expect(Val.assert(files, "emitted files").tableConfigs).not.toContain(
      "anchorTableId",
    );
    expect(result).toMatchObject({
      outcome: { kind: "ready" },
      plan: expect.arrayContaining([{ ...pairingLine, effects: [] }]),
    });
  });

  describe("a pairing the previous configs record", () => {
    beforeEach(recordRightsPairing);

    it("keeps the pairing in the configs a run with no alterations regenerates, planning nothing for it", () => {
      stubSheetsService({ sheets: [layoutSheet()] });

      const { result, files } = runLayout({});

      expect(Val.assert(files, "emitted files").tableConfigs).toMatch(
        recordedPairing,
      );
      expect(result).toMatchObject({ outcome: { kind: "sent" } });
      expect("landed" in result ? result.landed : []).not.toContainEqual(
        expect.objectContaining({ subject: pairingLine.subject }),
      );
    });

    it("counts the same pairing again as already met", () => {
      stubSheetsService({ sheets: [layoutSheet()] });

      const { result } = dryRunLayout(pairRight);

      expect(result).toMatchObject({
        outcome: { kind: "ready" },
        alreadyMet: [
          { subject: pairingLine.subject, what: "already layoutLeft" },
        ],
      });
    });

    it("answers the companion's anchor and that the two are paired either way round, and no for an unpaired Table", () => {
      expect(anchorTableOf("layoutRight")).toBe("layoutLeft");
      expect(anchorTableOf("layoutLeft")).toBeUndefined();
      expect(anchorTableOf("item")).toBeUndefined();
      expect(
        tablesArePaired({ first: "layoutRight", second: "layoutLeft" }),
      ).toBe(true);
      expect(
        tablesArePaired({ first: "layoutLeft", second: "layoutRight" }),
      ).toBe(true);
      expect(tablesArePaired({ first: "layoutLeft", second: "item" })).toBe(
        false,
      );
      expect(tablesArePaired({ first: "item", second: "log" })).toBe(false);
    });

    it.each([
      ["revoking its API access", { hasApiAccess: false }, "hasApiAccess"],
      ["deleting it", { isDeleted: true }, "isDeleted"],
    ])(
      "refuses %s before reading, naming it and its companion, and sends nothing",
      (_, entry, path) => {
        const service = stubSheetsService({ sheets: [layoutSheet()] });

        const { result, files } = runLayout({
          tables: { layoutLeft: entry },
        } as PendingAlterations);

        expect(files).toBeUndefined();
        expect(service.getCalls).toEqual([]);
        expect(result).toMatchObject({
          outcome: { kind: "refused" },
          refusals: [
            {
              kind: "anchorLeavesConfigs",
              table: "layoutLeft",
              path,
              companion: "layoutRight",
            },
          ],
        });
      },
    );

    it("refuses revoking the anchor's API access even when its companion's goes in the same run", () => {
      const service = stubSheetsService({ sheets: [layoutSheet()] });

      const { result } = dryRunLayout({
        tables: {
          layoutLeft: { hasApiAccess: false },
          layoutRight: { hasApiAccess: false },
        },
      } as PendingAlterations);

      expect(service.getCalls).toEqual([]);
      expect(result).toMatchObject({
        outcome: { kind: "refused" },
        refusals: [
          {
            kind: "anchorLeavesConfigs",
            table: "layoutLeft",
            path: "hasApiAccess",
            companion: "layoutRight",
          },
        ],
      });
    });

    it("refuses a pairing on a companion whose API access this run revokes, naming both Tables", () => {
      const service = stubSheetsService({ sheets: [layoutSheet()] });

      const { result } = dryRunLayout({
        tables: {
          layoutRight: { hasApiAccess: false, anchorTable: "layoutLeft" },
        },
      } as PendingAlterations);

      expect(service.getCalls).toEqual([]);
      expect(result).toMatchObject({
        outcome: { kind: "refused" },
        refusals: [
          {
            kind: "unpairableAnchor",
            table: "layoutRight",
            path: "anchorTable",
            anchor: "layoutLeft",
            reason: "companionLeaves",
          },
        ],
      });
    });
  });

  describe("beside a Table without API access on Item's tab", () => {
    const notesTableId = "notes";

    // Right of Item, past its columns, so the two Tables share no cell.
    function seedItemWithNotes(): FakeSheetsService {
      const notes = fakeTableSheet.build({
        sheetId: itemGid,
        title: "Item",
        tableId: notesTableId,
        name: "Desk Notes",
        columnConfigs: columnsByHeader({ headers: ["Note", "Owner"] }),
        columnNames: ["Note", "Owner"],
        bodyRows: [{ Note: "Call back" }],
        startColumnIndex: Object.keys(itemColumns).length + 2,
      });
      return stubSheetsService({
        sheets: [
          withTablesOf({ tab: itemSheet(), other: notes }),
          logSheet("=1"),
        ],
      });
    }

    function previousMapWithNotes(): IdNameMapGeneric {
      const map = previousItemAndLogMap();
      map.tables[notesTableId] = { name: "deskNotes", sheetGid: itemGid };
      const itemTab = Val.assert(map.tabs[String(itemGid)], "the item tab");
      itemTab.tableIds = [...itemTab.tableIds, notesTableId];
      return map;
    }

    // Wide, since the dev map's types don't hold Desk Notes.
    function runNotes(alterations: WideAlterations): SyncRun {
      return SyncCoordinator.init().run({
        isSending: true,
        intendedState: { alterations: alterations as PendingAlterations },
        previousIdNameMap: previousMapWithNotes(),
        forcedTraits: [],
        frame,
      });
    }

    const grantAndPair: WideAlterations = {
      tables: { deskNotes: { hasApiAccess: true, anchorTable: "item" } },
    };

    it("grants a Table API access and pairs it in one send, writing its column IDs and its config entry with the pairing", () => {
      const { grid } = seedItemWithNotes();

      const { result, files } = runNotes(grantAndPair);

      const emitted = Val.assert(files, "emitted files");
      const columnIdRow =
        grid.sheet(itemGid).values()[expectedSheetLayout.colIdRowIndex] ?? [];
      const columnIds = columnIdRow.filter((cell) =>
        String(cell).startsWith("c:dnt:"),
      );
      expect(columnIds).toHaveLength(2);
      expect(emitted.tableConfigs).toMatch(
        /"deskNotes": \{ "tableId": "notes"[^}]*"anchorTableId": "item" \}/,
      );
      expect(result).toMatchObject({
        outcome: { kind: "sent" },
        refusals: [],
        landed: expect.arrayContaining([
          {
            kind: "send",
            subject: { table: "deskNotes", path: "anchorTable" },
            what: "set to item",
          },
        ]),
      });
    });

    it("gives the companion no ID column on the grant's send: its columns stay as they were and its config records none", () => {
      const { grid } = seedItemWithNotes();
      const headerRowBefore = grid.sheet(itemGid).values()[
        expectedSheetLayout.tableHeaderRowIndex
      ];

      const { result, files } = runNotes(grantAndPair);

      expect(
        grid.sheet(itemGid).values()[expectedSheetLayout.tableHeaderRowIndex],
      ).toEqual(headerRowBefore);
      expect(grid.sheet(itemGid).hiddenColumnIndexes).toEqual([]);
      const emitted = Val.assert(files, "emitted files");
      expect(emitted.tableConfigs).toMatch(
        /"deskNotes": \{[^}]*"hasIdColumn": false/,
      );
      expect(
        parseIdNameMapFileSource(emitted.idNameMap).tables.notes?.columns?.id,
      ).toBeUndefined();
      expect(result).toMatchObject({ outcome: { kind: "sent" }, notices: [] });
      expect("landed" in result ? result.landed : []).not.toContainEqual(
        expect.objectContaining({
          subject: { table: "deskNotes", column: "id" },
        }),
      );
    });

    it("plans no ID column insert or fill for the companion on a dry run", () => {
      seedItemWithNotes();

      const { result } = SyncCoordinator.init().run({
        isSending: false,
        intendedState: { alterations: grantAndPair as PendingAlterations },
        previousIdNameMap: previousMapWithNotes(),
        forcedTraits: [],
        frame,
      });

      expect(result).toMatchObject({ outcome: { kind: "ready" } });
      expect("plan" in result ? result.plan : []).not.toContainEqual(
        expect.objectContaining({
          subject: { table: "deskNotes", column: "id" },
        }),
      );
    });

    it("counts an anchor granted API access in the same send as in the configs", () => {
      seedItemWithNotes();

      const { result, files } = runNotes({
        tables: {
          deskNotes: { hasApiAccess: true },
          item: { anchorTable: "deskNotes" },
        },
      });

      expect(Val.assert(files, "emitted files").tableConfigs).toMatch(
        /"item": \{[^}]*"anchorTableId": "notes" \}/,
      );
      expect(result).toMatchObject({ outcome: { kind: "sent" } });
    });

    it("still refuses any other entry beside the grant", () => {
      const service = seedItemWithNotes();

      const { result } = runNotes({
        tables: {
          deskNotes: {
            hasApiAccess: true,
            anchorTable: "item",
            columns: { note: { canBeEmpty: true } },
          },
        },
      });

      expect(service.getCalls).toEqual([]);
      expect(result).toMatchObject({
        outcome: { kind: "refused" },
        refusals: [
          {
            kind: "besideGrant",
            table: "deskNotes",
            path: "note.canBeEmpty",
          },
        ],
      });
    });

    it.each([
      ["isn't in the configs", "deskNotes", "notInConfigs"],
      ["sits on another tab", "log", "otherTab"],
      ["is the companion itself", "item", "itself"],
    ])(
      "refuses a pairing whose anchor %s before reading, naming both Tables, and sends nothing",
      (_, anchor, reason) => {
        const service = seedItemWithNotes();

        const { result, files } = runNotes({
          tables: { item: { anchorTable: anchor } },
        });

        expect(files).toBeUndefined();
        expect(service.getCalls).toEqual([]);
        expect(result).toMatchObject({
          outcome: { kind: "refused" },
          refusals: [
            {
              kind: "unpairableAnchor",
              table: "item",
              path: "anchorTable",
              anchor,
              reason,
            },
          ],
        });
      },
    );
  });
});

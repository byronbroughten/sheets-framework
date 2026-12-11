import { Val } from "@byronbroughten/utils/val";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { installedConfigs } from "../01_SpreadsheetSchema/configReaders/configRegister.ts";
import type { SyncRunResult } from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import {
  layoutGid,
  layoutOrigins,
  layoutSheet,
} from "../02_SpreadsheetRaw/spreadsheetRawTestSupport.ts";
import { stubLogger } from "../testSupport/fakeAppsScriptGlobals.ts";
import {
  type FakeSheetsService,
  stubSheetsService,
} from "../testSupport/fakeSheetsService.ts";
import { SyncCoordinator } from "./SyncCoordinator.ts";
import { frame, previousLayoutMap } from "./syncCoordinatorTestSupport.ts";

beforeEach(() => {
  stubLogger();
});

afterEach(() => {
  vi.restoreAllMocks();
});

// The layout fixture gives layoutLeft three body rows and layoutRight two.
const rightDrift = {
  kind: "companionLengthDrift",
  companion: "layoutRight",
  anchor: "layoutLeft",
  companionBodyRowCount: 2,
  anchorBodyRowCount: 3,
};

// The previous configs as a send that paired layoutRight with layoutLeft left them.
function recordRightsPairing(): void {
  const { tableConfigs } = installedConfigs();
  vi.spyOn(tableConfigs, "layoutRight", "get").mockReturnValue({
    ...tableConfigs.layoutRight,
    anchorTableId: "layoutLeft",
  } as typeof tableConfigs.layoutRight);
}

function runLayout({ isSending }: { isSending: boolean }): SyncRunResult {
  return SyncCoordinator.init().run({
    isSending,
    intendedState: { alterations: {} },
    previousIdNameMap: previousLayoutMap(),
    forcedTraits: [],
    frame,
  }).result;
}

// Each paired Table's first-column body cells, by its live extent.
function pairedEntries(
  grid: FakeSheetsService["grid"],
): Record<string, unknown[]> {
  const sheet = grid.sheet(layoutGid);
  return Object.fromEntries(
    ["layoutLeft", "layoutRight"].map((name) => {
      const { range } = Val.assert(
        sheet.tables.find((table) => table.name === name),
        `the ${name} Table`,
      );
      const startRowIndex = Val.assert(range?.startRowIndex, "start row");
      const endRowIndex = Val.assert(range?.endRowIndex, "end row");
      const colIndex = Val.assert(range?.startColumnIndex, "start column");
      const entries = sheet
        .values({ startRowIndex: startRowIndex + 1, endRowIndex })
        .map((row) => row[colIndex]);
      return [name, entries];
    }),
  );
}

function driftNotices(result: SyncRunResult): unknown[] {
  return result.notices.filter(({ kind }) => kind === "companionLengthDrift");
}

describe("SyncCoordinator.run over a recorded pair whose body row counts differ", () => {
  beforeEach(recordRightsPairing);

  it.each([true, false])(
    "gives one notice naming both Tables and their body row counts when isSending is %s",
    (isSending) => {
      stubSheetsService({ sheets: [layoutSheet()] });

      const result = runLayout({ isSending });

      expect(result.outcome.kind).toBe(isSending ? "sent" : "ready");
      expect(driftNotices(result)).toEqual([rightDrift]);
    },
  );

  // The send adds layoutLeft's ID column, which shifts columns but no row.
  it("leaves both Tables' rows as they were on a send", () => {
    const { grid } = stubSheetsService({ sheets: [layoutSheet()] });
    const before = pairedEntries(grid);

    runLayout({ isSending: true });

    expect(pairedEntries(grid)).toEqual(before);
    expect(before).toEqual({
      layoutLeft: ["Left one", "Left two", "Left three"],
      layoutRight: ["Right one", "Right two"],
    });
  });
});

describe("SyncCoordinator.run with no length drift to report", () => {
  it("gives no notice for a recorded pair with equal body row counts", () => {
    recordRightsPairing();
    const { startRowIndex } = layoutOrigins.layoutLeft;
    // The header row and two body rows, as layoutRight has.
    stubSheetsService({
      sheets: [layoutSheet({ layoutLeft: { endRowIndex: startRowIndex + 3 } })],
    });

    expect(driftNotices(runLayout({ isSending: false }))).toEqual([]);
  });

  it("gives no notice where no pairing is recorded, whatever the counts", () => {
    stubSheetsService({ sheets: [layoutSheet()] });

    expect(driftNotices(runLayout({ isSending: false }))).toEqual([]);
  });
});

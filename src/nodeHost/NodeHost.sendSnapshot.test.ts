import { Val } from "@byronbroughten/utils/val";
import { describe, expect, it, vi } from "vitest";

import {
  googleRawRequest,
  type GoogleRequest,
  type GoogleSheetsAPI,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import { SheetIndex } from "../00_Source/RawSource/SheetIndex.ts";
import { installedConfigs } from "../01_SpreadsheetSchema/configReaders/configRegister.ts";
import type { ForcedTrait } from "../01_SpreadsheetSchema/configReaders/syncRunResult.ts";
import { fakeSheetsHttpTransport } from "../testSupport/fakeSheetsHttpTransport.ts";
import {
  type FakeSheetsService,
  stubSheetsService,
} from "../testSupport/fakeSheetsService.ts";
import {
  type FakeBodyRow,
  type FakeTableColumn,
  fakeTableSheet,
} from "../testSupport/fakeSheetsService/fakeTableSheet.ts";
import type { ConfirmedList, HeldList } from "./EnteredDataGate.ts";
import { GateReport } from "./GateReport.ts";
import { heldGroups } from "./heldGroups.ts";
import { NodeHost } from "./NodeHost.ts";
import type { SendSnapshot } from "./SendSnapshotTaker.ts";

const spreadsheetId = "spreadsheet-under-test";
const gateTarget = "app:spreadsheet-under-test";

// The Widget Table, where the layout puts it: column IDs in row 0, header in row 3, data from row 4.
const widget = { gid: 0, title: "Widget", endRow: 7 };
const widgetColumns = {
  id: { columnId: "col-id", header: "ID" },
  name: { columnId: "col-name", header: "Name" },
  amount: { columnId: "col-amount", header: "Amount" },
  note: { columnId: "col-note", header: "Note" },
};
type WidgetColumn = keyof typeof widgetColumns;
const widgetColumnNames: WidgetColumn[] = ["id", "name", "amount", "note"];
// The third row has no row ID yet.
const widgetBodyRows: FakeBodyRow<WidgetColumn>[] = [
  { id: "row-1", name: "Sprocket", amount: 1200 },
  { id: "row-2", name: "Gizmo", amount: 50, note: "late" },
  { name: "Doohickey", amount: 3 },
];
const versionHistoryLine =
  "undone only by the spreadsheet's version history: the send snapshot can't hold it";
// A tab with no Table the run reads.
const scratch = { gid: 6, title: "Scratch" };

function widgetCol(column: WidgetColumn): number {
  return widgetColumnNames.indexOf(column);
}

function seedFake(blankColumnIds: WidgetColumn[]): FakeSheetsService {
  const columnConfigs: Record<WidgetColumn, FakeTableColumn> = {
    ...widgetColumns,
  };
  for (const column of blankColumnIds) {
    columnConfigs[column] = { ...widgetColumns[column], columnId: "" };
  }
  return stubSheetsService({
    sheets: [
      fakeTableSheet.build({
        sheetId: widget.gid,
        title: widget.title,
        name: widget.title,
        columnConfigs,
        columnNames: widgetColumnNames,
        bodyRows: widgetBodyRows,
      }),
      { sheetId: scratch.gid, title: scratch.title, rows: [["kept"]] },
    ],
  });
}

interface SnapshotCase {
  flushes: GoogleRequest[][];
  forcedTraits?: ForcedTrait[];
  // No read before the flushes, so every cell they write is unread.
  isWidgetUnread?: boolean;
  // The read starts at the header row, so it never sees the column IDs.
  isColumnIdRowUnread?: boolean;
  // Columns whose column-ID cell is blank on the sheet.
  blankColumnIds?: WidgetColumn[];
  // Given the snapshot before each flush; a throw stops that flush.
  keepSnapshot?: (snapshot: SendSnapshot) => void;
}

interface HostSeed {
  isDryRun: boolean;
  confirmedList: ConfirmedList | undefined;
  snapshotCase: SnapshotCase;
}

interface SeededHost {
  host: NodeHost;
  fake: FakeSheetsService;
  // Every request URL the host sent, reads included.
  urls: string[];
}

function seedHost({
  isDryRun,
  confirmedList,
  snapshotCase,
}: HostSeed): SeededHost {
  const fake = seedFake(snapshotCase.blankColumnIds ?? []);
  const answer = fakeSheetsHttpTransport(fake);
  const urls: string[] = [];
  const host = NodeHost.init({
    configs: installedConfigs(),
    spreadsheetId,
    transport: (request) => {
      urls.push(request.url);
      return answer(request);
    },
    isDryRun,
    log: vi.fn(),
    enteredDataGate: {
      target: gateTarget,
      confirmedList,
      dropdownStyleReset: undefined,
      forcedTraits: snapshotCase.forcedTraits,
      hash: (input) => `hash(${input})`,
    },
    keepSnapshot: snapshotCase.keepSnapshot,
  });
  return { host, fake, urls };
}

function readWidget(api: GoogleSheetsAPI, isColumnIdRowUnread = false): void {
  api.fetchGrid(
    [
      {
        sheetId: widget.gid,
        startRowIndex: SheetIndex.row(isColumnIdRowUnread ? 3 : 0),
        endRowIndex: SheetIndex.row(widget.endRow),
        startColumnIndex: SheetIndex.col(0),
        endColumnIndex: SheetIndex.col(widgetColumnNames.length),
      },
    ],
    { includeProgrammaticFacts: false },
  );
}

function runFlushes(
  host: NodeHost,
  { flushes, isWidgetUnread, isColumnIdRowUnread }: SnapshotCase,
): void {
  const api = host.googleSheetsAPI;
  if (!isWidgetUnread) readWidget(api, isColumnIdRowUnread);
  for (const requests of flushes) {
    api.flush(
      requests.map((request) => ({
        kind: "raw",
        request: googleRawRequest(request),
      })),
    );
  }
}

function dryRun(snapshotCase: SnapshotCase): NodeHost {
  const { host } = seedHost({
    isDryRun: true,
    confirmedList: undefined,
    snapshotCase,
  });
  runFlushes(host, snapshotCase);
  return host;
}

function dryRunHeldList(snapshotCase: SnapshotCase): HeldList {
  return Val.assert(dryRun(snapshotCase).heldList, "heldList");
}

// The held block as the dry run prints it.
function dryRunHeldText(snapshotCase: SnapshotCase): string {
  const heldList = dryRunHeldList(snapshotCase);
  return GateReport.heldSections({
    block: {
      groups: heldGroups(heldList),
      token: heldList.token,
      fullListPath: ".probe/sync-held.json",
    },
    forcedGroups: [],
  }).join("\n");
}

// A dry run for the token, then the send it covers, given the held list as the held file keeps it.
function confirmedSend(snapshotCase: SnapshotCase) {
  const { token, flushes } = dryRunHeldList(snapshotCase);
  const seeded = seedHost({
    isDryRun: false,
    confirmedList: { token, flushes },
    snapshotCase,
  });
  runFlushes(seeded.host, snapshotCase);
  return {
    ...seeded,
    snapshot: seeded.host.sendSnapshot,
    batchGets: seeded.urls.filter((url) => url.includes("/values:batchGet")),
  };
}

function writeCell(
  sheetId: number,
  rowIndex: number,
  colIndex: number,
  value: GoogleAppsScript.Sheets.Schema.ExtendedValue,
): GoogleRequest {
  return {
    updateCells: {
      range: {
        sheetId,
        startRowIndex: rowIndex,
        endRowIndex: rowIndex + 1,
        startColumnIndex: colIndex,
        endColumnIndex: colIndex + 1,
      },
      rows: [{ values: [{ userEnteredValue: value }] }],
      fields: "userEnteredValue",
    },
  };
}

const overwriteSprocket = writeCell(widget.gid, 4, widgetCol("amount"), {
  numberValue: 900,
});
const noteSprocket = writeCell(widget.gid, 4, widgetCol("note"), {
  stringValue: "memo",
});
const deleteNoteColumn: GoogleRequest = {
  deleteRange: {
    range: {
      sheetId: widget.gid,
      startColumnIndex: widgetCol("note"),
      endColumnIndex: widgetCol("note") + 1,
    },
    shiftDimension: "COLUMNS",
  },
};
const deleteNameColumn: GoogleRequest = {
  deleteRange: {
    range: {
      sheetId: widget.gid,
      startColumnIndex: widgetCol("name"),
      endColumnIndex: widgetCol("name") + 1,
    },
    shiftDimension: "COLUMNS",
  },
};
const replaceSprocket: GoogleRequest = {
  findReplace: { find: "Sprocket", replacement: "Cog", allSheets: true },
};
const overwriteScratch = writeCell(scratch.gid, 0, 0, {
  stringValue: "gone",
});
// Gizmo's note, one column left of where the read saw it once the Name column is deleted.
const overwriteShiftedNote = writeCell(widget.gid, 5, widgetCol("amount"), {
  stringValue: "early",
});

const widgetTable = {
  sheetGid: widget.gid,
  tabTitle: widget.title,
  table: widget.title,
  tableId: `fake-table-${widget.gid}`,
  columnIdRowIndex: 0,
  idColumnId: "col-id",
};

describe("NodeHost.sendSnapshot", () => {
  it("holds an overwritten cell by its row ID and column ID, with what it held and what the send wrote, from the run's reads alone", () => {
    const { snapshot, batchGets } = confirmedSend({
      flushes: [[overwriteSprocket, noteSprocket]],
    });

    expect(snapshot).toEqual({
      columns: [
        {
          ...widgetTable,
          header: "Amount",
          columnId: "col-amount",
          colIndex: widgetCol("amount"),
          headValues: ["col-amount", "", "", "Amount"],
          cells: [
            {
              rowId: "row-1",
              before: 1200,
              after: { kind: "value", value: 900 },
            },
          ],
        },
      ],
      versionHistoryItems: [],
    });
    expect(batchGets).toEqual([]);
  });

  it("holds a deleted column's cells and head rows, so it can be recreated", () => {
    const { snapshot } = confirmedSend({ flushes: [[deleteNoteColumn]] });

    expect(snapshot?.columns).toEqual([
      expect.objectContaining({
        header: "Note",
        columnId: "col-note",
        colIndex: widgetCol("note"),
        headValues: ["col-note", "", "", "Note"],
        cells: [{ rowId: "row-2", before: "late", after: { kind: "deleted" } }],
      }),
    ]);
  });

  it("keeps a later flush's cells in the column an earlier flush's cells began", () => {
    const { snapshot } = confirmedSend({
      flushes: [
        [overwriteSprocket],
        [writeCell(widget.gid, 5, widgetCol("amount"), { numberValue: 1 })],
      ],
    });

    expect(snapshot?.columns.map(({ cells }) => cells)).toEqual([
      [
        { rowId: "row-1", before: 1200, after: { kind: "value", value: 900 } },
        { rowId: "row-2", before: 50, after: { kind: "value", value: 1 } },
      ],
    ]);
  });

  it("keeps a later flush's held cell after an earlier flush shifted columns, keyed by the IDs the reads saw", () => {
    const { snapshot } = confirmedSend({
      flushes: [[deleteNameColumn], [overwriteShiftedNote]],
    });

    expect(
      snapshot?.columns.map(({ header, cells }) => [header, cells]),
    ).toEqual([
      [
        "Name",
        [
          { rowId: "row-1", before: "Sprocket", after: { kind: "deleted" } },
          { rowId: "row-2", before: "Gizmo", after: { kind: "deleted" } },
        ],
      ],
      [
        "Note",
        [
          {
            rowId: "row-2",
            before: "late",
            after: { kind: "value", value: "early" },
          },
        ],
      ],
    ]);
    expect(snapshot?.versionHistoryItems).toEqual([
      expect.objectContaining({
        kind: "enteredData",
        cell: expect.objectContaining({
          column: "Name",
          row: { sheetRow: 7, nameValue: "Doohickey" },
        }),
      }),
    ]);
  });

  it("keys a row whose row ID read blank on the ID the same flush fills", () => {
    const { snapshot } = confirmedSend({
      flushes: [
        [
          writeCell(widget.gid, 6, widgetCol("id"), { stringValue: "row-3" }),
          writeCell(widget.gid, 6, widgetCol("amount"), { numberValue: 4 }),
        ],
      ],
    });

    expect(snapshot?.columns.map(({ cells }) => cells)).toEqual([
      [{ rowId: "row-3", before: 3, after: { kind: "value", value: 4 } }],
    ]);
    expect(snapshot?.versionHistoryItems).toEqual([]);
  });

  it("names a findReplace and a cell no Table read covers as undone only by version history", () => {
    const { snapshot } = confirmedSend({
      flushes: [[replaceSprocket], [overwriteScratch]],
      isWidgetUnread: true,
    });

    expect(snapshot?.columns).toEqual([]);
    expect(snapshot?.versionHistoryItems.map(({ kind }) => kind)).toEqual([
      "findReplace",
      "unreadCell",
    ]);
  });

  it("names the same items in the dry run's held groups as undone only by version history", () => {
    const groups = heldGroups(
      dryRunHeldList({ flushes: [[overwriteSprocket], [replaceSprocket]] }),
    );

    expect(groups).toEqual([
      expect.objectContaining({
        subject: { table: widget.title, column: "Amount" },
      }),
      expect.objectContaining({
        what: expect.stringContaining("Sprocket"),
        isUndoneOnlyByVersionHistory: true,
      }),
    ]);
    expect(groups[0]).not.toHaveProperty("isUndoneOnlyByVersionHistory");
  });

  it("names in the dry run a held column whose column ID is blank as undone only by version history, and a held cell after a column shift as kept", () => {
    const snapshotCase = {
      flushes: [[overwriteSprocket, deleteNameColumn], [overwriteShiftedNote]],
      blankColumnIds: ["amount"],
    } satisfies SnapshotCase;

    const text = dryRunHeldText(snapshotCase);

    expect(text).toContain(
      [
        "Widget › Amount  the send overwrites or deletes entered data in 1 cell:",
        `  ${versionHistoryLine}`,
      ].join("\n"),
    );
    expect(text).toContain(
      [
        "Widget › Note  the send overwrites or deletes entered data in 1 cell:",
        '  row-2  ""late""  → ""early""',
      ].join("\n"),
    );
    const { snapshot } = confirmedSend(snapshotCase);
    expect(snapshot?.columns.map(({ header }) => header)).toEqual([
      "Name",
      "Note",
    ]);
    expect(
      snapshot?.versionHistoryItems.map((item) =>
        "cell" in item ? item.cell.column : item.kind,
      ),
    ).toEqual(["Amount", "Name"]);
  });

  it("names in the dry run a held cell whose column can't be resolved, as no read covered its tab, as the snapshot leaves it to version history", () => {
    const snapshotCase = {
      flushes: [[overwriteScratch]],
      isWidgetUnread: true,
    } satisfies SnapshotCase;

    const text = dryRunHeldText(snapshotCase);

    expect(text).toContain(
      [
        `tab gid ${scratch.gid} › A  the send writes 1 cell no read covered, so they may hold entered data:`,
        `  ${versionHistoryLine}`,
      ].join("\n"),
    );
    const { snapshot } = confirmedSend(snapshotCase);
    expect(snapshot?.columns).toEqual([]);
    expect(snapshot?.versionHistoryItems.map(({ kind }) => kind)).toEqual([
      "unreadCell",
    ]);
  });

  it("reads the column-ID cells the run never read in one batchGet, keeping the column", () => {
    const { snapshot, batchGets } = confirmedSend({
      flushes: [[overwriteSprocket]],
      isColumnIdRowUnread: true,
    });

    expect(snapshot?.columns).toEqual([
      expect.objectContaining({
        columnId: "col-amount",
        idColumnId: "col-id",
        cells: [expect.objectContaining({ rowId: "row-1", before: 1200 })],
      }),
    ]);
    expect(batchGets).toHaveLength(1);
  });

  it("leaves a cell to version history when the column-ID cell it reads for is blank", () => {
    const snapshotCase = {
      flushes: [[overwriteSprocket]],
      blankColumnIds: ["amount"],
      isColumnIdRowUnread: true,
    } satisfies SnapshotCase;

    const text = dryRunHeldText(snapshotCase);

    expect(text).toContain(
      "Widget › Amount  the send overwrites or deletes entered data in 1 cell:",
    );
    expect(text).not.toContain(versionHistoryLine);
    const { snapshot } = confirmedSend(snapshotCase);
    expect(snapshot?.columns).toEqual([]);
    expect(snapshot?.versionHistoryItems).toEqual([
      expect.objectContaining({
        kind: "enteredData",
        cell: expect.objectContaining({ column: "Amount" }),
      }),
    ]);
  });

  it("gives the same token whether or not the snapshot leaves the held cells to version history", () => {
    const held = dryRunHeldList({ flushes: [[overwriteSprocket]] });
    const blankIdHeld = dryRunHeldList({
      flushes: [[overwriteSprocket]],
      blankColumnIds: ["amount"],
    });

    expect(blankIdHeld.flushes).toEqual(held.flushes);
    expect(blankIdHeld.versionHistoryItems).not.toEqual(
      held.versionHistoryItems,
    );
    expect(blankIdHeld.token).toBe(held.token);
  });

  it("snapshots a forced send's traits though the send holds no cell", () => {
    const trait = { table: widget.title, column: "Amount", trait: "valueName" };

    const { snapshot } = confirmedSend({
      flushes: [[noteSprocket]],
      forcedTraits: [trait],
    });

    expect(snapshot).toEqual({
      columns: [],
      versionHistoryItems: [{ kind: "forcedTrait", trait }],
    });
  });

  it("takes none on a dry run", () => {
    expect(dryRun({ flushes: [[overwriteSprocket]] }).sendSnapshot).toBe(
      undefined,
    );
  });

  it("takes an empty one on a send with nothing held", () => {
    expect(confirmedSend({ flushes: [[noteSprocket]] }).snapshot).toEqual({
      columns: [],
      versionHistoryItems: [],
    });
  });
});

describe("NodeHost's keepSnapshot", () => {
  it("is given the snapshot before each flush goes out, the flush's own cells included", () => {
    const kept: string[] = [];

    confirmedSend({
      flushes: [[overwriteSprocket], [noteSprocket]],
      keepSnapshot: (snapshot) =>
        kept.push(snapshot.columns.map(({ header }) => header).join()),
    });

    expect(kept).toEqual(["Amount", "Amount"]);
  });

  it("stops the flush when it throws, leaving the grid as it was", () => {
    const { token, flushes } = dryRunHeldList({
      flushes: [[overwriteSprocket]],
    });
    const { host, fake } = seedHost({
      isDryRun: false,
      confirmedList: { token, flushes },
      snapshotCase: {
        flushes: [[overwriteSprocket]],
        keepSnapshot: () => {
          throw new Error("The snapshot couldn't be written.");
        },
      },
    });
    const before = fake.grid.sheet(widget.gid).values();

    expect(() => runFlushes(host, { flushes: [[overwriteSprocket]] })).toThrow(
      "The snapshot couldn't be written.",
    );
    expect(fake.grid.sheet(widget.gid).values()).toEqual(before);
  });
});

import { Val } from "@byronbroughten/utils/val";
import { describe, expect, it, vi } from "vitest";

import {
  googleRawRequest,
  type GoogleRequest,
  type GoogleSheetsAPI,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import { SheetIndex } from "../00_Source/RawSource/SheetIndex.ts";
import { installedConfigs } from "../01_SpreadsheetSchema/configReaders/configRegister.ts";
import type {
  PlannedTrait,
  SnapshotHeaderTrait,
} from "../01_SpreadsheetSchema/snapshotTraits.ts";
import { fakeSheetsHttpTransport } from "../testSupport/fakeSheetsHttpTransport.ts";
import { stubSheetsService } from "../testSupport/fakeSheetsService.ts";
import {
  type FakeBodyRow,
  type FakeTableColumn,
  fakeTableSheet,
} from "../testSupport/fakeSheetsService/fakeTableSheet.ts";
import { heldMarks } from "../testSupport/heldMarks.ts";
import type { ConfirmedList, HeldList } from "./EnteredDataGate.ts";
import { GateReport } from "./GateReport.ts";
import { heldGroups } from "./heldGroups.ts";
import { NodeHost } from "./NodeHost.ts";

const spreadsheetId = "spreadsheet-under-test";
const gateTarget = "app:spreadsheet-under-test";

// The Widget Table, where the layout puts it: column IDs in row 0, header in row 3, data from row 4.
const widget = { gid: 0, title: "Widget", endRow: 6 };
const widgetColumns = {
  id: { columnId: "col-id", header: "ID" },
  name: { columnId: "col-name", header: "Name" },
  amount: { columnId: "col-amount", header: "Amount" },
  note: { columnId: "col-note", header: "Note" },
};
type WidgetColumn = keyof typeof widgetColumns;
const widgetColumnNames: WidgetColumn[] = ["id", "name", "amount", "note"];
const widgetBodyRows: FakeBodyRow<WidgetColumn>[] = [
  { id: "row-1", name: "Sprocket", amount: 1200 },
  { id: "row-2", name: "Gizmo", amount: 50, note: "late" },
];
// A tab with no Table the run reads.
const scratch = { gid: 6, title: "Scratch" };

function widgetCol(column: WidgetColumn): number {
  return widgetColumnNames.indexOf(column);
}

function seedFake({
  blankColumnIds = [],
  isIdColumnDeleted,
  bodyRows = widgetBodyRows,
}: SnapshotCase) {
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
        columnNames: isIdColumnDeleted
          ? widgetColumnNames.filter((column) => column !== "id")
          : widgetColumnNames,
        bodyRows,
      }),
      { sheetId: scratch.gid, title: scratch.title, rows: [["kept"]] },
    ],
  });
}

interface SnapshotCase {
  flushes: GoogleRequest[][];
  // The traits sync plans before the first flush.
  plannedTraits?: PlannedTrait[];
  // No read before the flushes, so every cell they write is unread.
  isWidgetUnread?: boolean;
  // The flushes, by index, the Widget tab is read again before.
  rereadsBefore?: number[];
  // The read starts at the header row, so it never sees the column IDs.
  isColumnIdRowUnread?: boolean;
  // Columns whose column-ID cell is blank on the sheet.
  blankColumnIds?: WidgetColumn[];
  // A person deleted the Widget Table's ID column, so the columns right of it sit one to the left.
  isIdColumnDeleted?: boolean;
  // The Widget Table's rows, where not the usual ones.
  bodyRows?: FakeBodyRow<WidgetColumn>[];
}

interface HostSeed {
  isDryRun: boolean;
  confirmedList: ConfirmedList | undefined;
  snapshotCase: SnapshotCase;
}

function seedHost({
  isDryRun,
  confirmedList,
  snapshotCase,
}: HostSeed): NodeHost {
  return NodeHost.init({
    configs: installedConfigs(),
    spreadsheetId,
    transport: fakeSheetsHttpTransport(seedFake(snapshotCase)),
    isDryRun,
    log: vi.fn(),
    enteredDataGate: {
      target: gateTarget,
      confirmedList,
      dropdownStyleReset: undefined,
      hash: (input) => `hash(${input})`,
    },
  }).planSnapshotTraits(snapshotCase.plannedTraits ?? []);
}

interface WidgetRows {
  startRow: number;
  endRow: number;
}

function readWidget(
  api: GoogleSheetsAPI,
  { startRow, endRow }: WidgetRows,
): void {
  api.fetchGrid(
    [
      {
        sheetId: widget.gid,
        startRowIndex: SheetIndex.row(startRow),
        endRowIndex: SheetIndex.row(endRow),
        startColumnIndex: SheetIndex.col(0),
        endColumnIndex: SheetIndex.col(widgetColumnNames.length),
      },
    ],
    { shouldIncludeProgrammaticFacts: false },
  );
}

function runFlushes(
  host: NodeHost,
  {
    flushes,
    isWidgetUnread,
    isColumnIdRowUnread,
    rereadsBefore = [],
  }: SnapshotCase,
): void {
  const api = host.googleSheetsAPI;
  if (!isWidgetUnread) {
    readWidget(api, {
      startRow: isColumnIdRowUnread ? 3 : 0,
      endRow: widget.endRow,
    });
  }
  for (const [flushIndex, requests] of flushes.entries()) {
    if (rereadsBefore.includes(flushIndex)) {
      // One row further, for the row a flush inserted.
      readWidget(api, { startRow: 0, endRow: widget.endRow + 1 });
    }
    api.flush(
      requests.map((request) => ({
        kind: "raw",
        request: googleRawRequest(request),
      })),
    );
  }
}

function dryRun(snapshotCase: SnapshotCase) {
  const host = seedHost({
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
  const { token, unrestorableFlushes } = dryRunHeldList(snapshotCase);
  const host = seedHost({
    isDryRun: false,
    confirmedList: { token, unrestorableFlushes },
    snapshotCase,
  });
  runFlushes(host, snapshotCase);
  return { snapshot: host.sendSnapshot() };
}

function writeCell({
  sheetId,
  rowIndex,
  colIndex,
  value,
}: {
  sheetId: number;
  rowIndex: number;
  colIndex: number;
  value: GoogleAppsScript.Sheets.Schema.ExtendedValue;
}): GoogleRequest {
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

const overwriteSprocket = writeCell({
  sheetId: widget.gid,
  rowIndex: 4,
  colIndex: widgetCol("amount"),
  value: {
    numberValue: 900,
  },
});
const noteSprocket = writeCell({
  sheetId: widget.gid,
  rowIndex: 4,
  colIndex: widgetCol("note"),
  value: {
    stringValue: "memo",
  },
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
const overwriteScratch = writeCell({
  sheetId: scratch.gid,
  rowIndex: 0,
  colIndex: 0,
  value: {
    stringValue: "gone",
  },
});

// Gizmo's row with a blank ID, and a flush's write that fills it.
const gizmoWithoutId: FakeBodyRow<WidgetColumn>[] = [
  { id: "row-1", name: "Sprocket", amount: 1200 },
  { name: "Gizmo", amount: 50, note: "late" },
];
const fillGizmoId = writeCell({
  sheetId: widget.gid,
  rowIndex: 5,
  colIndex: widgetCol("id"),
  value: {
    stringValue: "row-filled",
  },
});

const formulaNoteRows: FakeBodyRow<WidgetColumn>[] = [
  {
    id: "row-1",
    name: "Sprocket",
    amount: 1200,
    note: { value: "=1+1", isFormula: true },
  },
  { id: "row-2", name: "Gizmo", amount: 50 },
];

const lateSprocketRows: FakeBodyRow<WidgetColumn>[] = [
  { id: "row-1", name: "Sprocket", amount: 1200, note: "late" },
  { id: "row-2", name: "Gizmo", amount: 50 },
];

function cellRange({
  rowIndex,
  colIndex,
}: {
  rowIndex: number;
  colIndex: number;
}) {
  return {
    sheetId: widget.gid,
    startRowIndex: rowIndex,
    endRowIndex: rowIndex + 1,
    startColumnIndex: colIndex,
    endColumnIndex: colIndex + 1,
  };
}

function insertRow(rowIndex: number): GoogleRequest {
  return {
    insertDimension: {
      range: {
        sheetId: widget.gid,
        dimension: "ROWS",
        startIndex: rowIndex,
        endIndex: rowIndex + 1,
      },
    },
  };
}

// The Widget Table's whole height, in one column of the grid.
function tableColumnRange(colIndex: number) {
  return {
    ...cellRange({ rowIndex: 0, colIndex }),
    endRowIndex: widget.endRow,
  };
}

// As a column move queues it: a gap inserted, the column cut into it, then its emptied place deleted.
const movedAmountCol = widgetCol("name");
const moveAmountBeforeName: GoogleRequest[] = [
  {
    insertRange: {
      range: tableColumnRange(movedAmountCol),
      shiftDimension: "COLUMNS",
    },
  },
  {
    cutPaste: {
      source: tableColumnRange(widgetCol("amount") + 1),
      destination: {
        sheetId: widget.gid,
        rowIndex: 0,
        columnIndex: movedAmountCol,
      },
    },
  },
  {
    deleteRange: {
      range: tableColumnRange(widgetCol("amount") + 1),
      shiftDimension: "COLUMNS",
    },
  },
];

// Each saved column's written values, by its header.
function writtenByHeader(snapshotCase: SnapshotCase) {
  const { snapshot } = confirmedSend(snapshotCase);
  return Object.fromEntries(
    (snapshot?.columns ?? []).map(({ header, writtenByRowId }) => [
      header,
      writtenByRowId,
    ]),
  );
}

// The Widget tab as the fixture seeds it, blank cells as batchGet gives them.
const blankRow = widgetColumnNames.map(() => "");
const seededRows: unknown[][] = [
  widgetColumnNames.map((column) => widgetColumns[column].columnId),
  blankRow,
  blankRow,
  widgetColumnNames.map((column) => widgetColumns[column].header),
  ...widgetBodyRows.map((row) =>
    widgetColumnNames.map((column) => row[column] ?? ""),
  ),
];

// A seeded column as the snapshot saves it: head rows by position, each body cell by its row's ID.
function seededColumn(column: WidgetColumn) {
  const colIndex = widgetCol(column);
  return {
    headValues: seededRows.slice(0, 4).map((row) => row[colIndex]),
    cellsByRowId: Object.fromEntries(
      widgetBodyRows.map((row) => [row.id, row[column] ?? ""]),
    ),
    cellsWithoutRowId: [],
  };
}

describe("NodeHost.sendSnapshot", () => {
  it("holds an overwritten column whole by its column ID, with its Table's ID, each cell by its row's ID", () => {
    const { snapshot } = confirmedSend({
      flushes: [[overwriteSprocket, noteSprocket]],
    });

    expect(snapshot?.columns).toEqual([
      {
        sheetGid: widget.gid,
        tabTitle: widget.title,
        table: widget.title,
        tableId: `fake-table-${widget.gid}`,
        header: "Amount",
        columnId: "col-amount",
        colIndex: widgetCol("amount"),
        columnIdRowIndex: 0,
        idColumnId: "col-id",
        ...seededColumn("amount"),
        writtenByRowId: { "row-1": 900 },
      },
    ]);
    expect(snapshot?.versionHistoryItems).toEqual([]);
  });

  describe("the written values it records by row ID", () => {
    it("holds a blank the send filled, though nothing held it", () => {
      expect(
        writtenByHeader({
          flushes: [
            [
              noteSprocket,
              writeCell({
                sheetId: widget.gid,
                rowIndex: 5,
                colIndex: widgetCol("note"),
                value: {
                  stringValue: "on time",
                },
              }),
            ],
          ],
        }),
      ).toEqual({ Note: { "row-1": "memo", "row-2": "on time" } });
    });

    it("holds a blank filled by a flush before the one that saves its column, moved by a row inserted between them", () => {
      expect(
        writtenByHeader({
          flushes: [
            [
              writeCell({
                sheetId: widget.gid,
                rowIndex: 5,
                colIndex: widgetCol("note"),
                value: {
                  stringValue: "on time",
                },
              }),
            ],
            [insertRow(5)],
            [noteSprocket],
          ],
          rereadsBefore: [2],
          bodyRows: lateSprocketRows,
        }),
      ).toEqual({ Note: { "row-1": "memo", "row-2": "on time" } });
    });

    it("holds the last of two flushes' writes to a cell", () => {
      expect(
        writtenByHeader({
          flushes: [
            [overwriteSprocket],
            [
              writeCell({
                sheetId: widget.gid,
                rowIndex: 4,
                colIndex: widgetCol("amount"),
                value: { numberValue: 1 },
              }),
            ],
          ],
        }),
      ).toEqual({ Amount: { "row-1": 1 } });
    });

    it("holds a cleared cell as blank", () => {
      expect(
        writtenByHeader({
          flushes: [
            [
              writeCell({
                sheetId: widget.gid,
                rowIndex: 4,
                colIndex: widgetCol("amount"),
                value: {},
              }),
            ],
          ],
        }),
      ).toEqual({ Amount: { "row-1": "" } });
    });

    it("holds a formula as its text and a checkbox as its boolean", () => {
      expect(
        writtenByHeader({
          flushes: [
            [
              writeCell({
                sheetId: widget.gid,
                rowIndex: 4,
                colIndex: widgetCol("amount"),
                value: {
                  formulaValue: "=1+1",
                },
              }),
              writeCell({
                sheetId: widget.gid,
                rowIndex: 5,
                colIndex: widgetCol("amount"),
                value: {
                  boolValue: false,
                },
              }),
            ],
          ],
        }),
      ).toEqual({ Amount: { "row-1": "=1+1", "row-2": false } });
    });

    it("keys a row whose blank ID the flush fills by that ID", () => {
      expect(
        writtenByHeader({
          flushes: [
            [
              fillGizmoId,
              writeCell({
                sheetId: widget.gid,
                rowIndex: 5,
                colIndex: widgetCol("amount"),
                value: {
                  numberValue: 60,
                },
              }),
            ],
          ],
          bodyRows: gizmoWithoutId,
        }),
      ).toEqual({ Amount: { "row-filled": 60 } });
    });

    it("keys a write after a later row insert to the row it lands on", () => {
      expect(
        writtenByHeader({
          flushes: [
            [overwriteSprocket],
            [
              insertRow(5),
              writeCell({
                sheetId: widget.gid,
                rowIndex: 5,
                colIndex: widgetCol("amount"),
                value: {
                  numberValue: 3,
                },
              }),
              writeCell({
                sheetId: widget.gid,
                rowIndex: 6,
                colIndex: widgetCol("amount"),
                value: {
                  numberValue: 60,
                },
              }),
            ],
          ],
        }),
      ).toEqual({ Amount: { "row-1": 900, "row-2": 60 } });
    });

    it("keeps a moved column's written values, those written after the move included", () => {
      expect(
        writtenByHeader({
          flushes: [
            [
              overwriteSprocket,
              ...moveAmountBeforeName,
              writeCell({
                sheetId: widget.gid,
                rowIndex: 5,
                colIndex: movedAmountCol,
                value: { numberValue: 60 },
              }),
            ],
          ],
        }),
      ).toMatchObject({ Amount: { "row-1": 900, "row-2": 60 } });
    });

    it("holds the cells a cut of part of a column empties and lands on", () => {
      expect(
        writtenByHeader({
          flushes: [
            [
              {
                cutPaste: {
                  source: cellRange({
                    rowIndex: 4,
                    colIndex: widgetCol("amount"),
                  }),
                  destination: {
                    sheetId: widget.gid,
                    rowIndex: 5,
                    columnIndex: widgetCol("amount"),
                  },
                },
              },
            ],
          ],
        }),
      ).toEqual({ Amount: { "row-1": "", "row-2": 1200 } });
    });

    it("holds none for a cell the plan can't tell: one a formula was copied to or one a findReplace may have changed", () => {
      const copyFormula: GoogleRequest = {
        copyPaste: {
          source: cellRange({ rowIndex: 4, colIndex: widgetCol("note") }),
          destination: cellRange({
            rowIndex: 4,
            colIndex: widgetCol("amount"),
          }),
          pasteType: "PASTE_FORMULA",
        },
      };
      expect(
        writtenByHeader({
          flushes: [[overwriteSprocket], [copyFormula]],
          bodyRows: formulaNoteRows,
        }),
      ).toEqual({ Amount: {} });
      expect(
        writtenByHeader({ flushes: [[overwriteSprocket, replaceSprocket]] }),
      ).toEqual({ Amount: {} });
    });

    it("keeps a write made before a sort on its row, and holds none once a write after it may have landed there", () => {
      const sortWidgets: GoogleRequest = {
        sortRange: {
          range: {
            sheetId: widget.gid,
            startRowIndex: 4,
            endRowIndex: 6,
            startColumnIndex: 0,
            endColumnIndex: widgetColumnNames.length,
          },
          sortSpecs: [
            { dimensionIndex: widgetCol("name"), sortOrder: "ASCENDING" },
          ],
        },
      };
      expect(
        writtenByHeader({ flushes: [[overwriteSprocket, sortWidgets]] }),
      ).toEqual({ Amount: { "row-1": 900 } });
      expect(
        writtenByHeader({
          flushes: [
            [overwriteSprocket, sortWidgets],
            [
              writeCell({
                sheetId: widget.gid,
                rowIndex: 4,
                colIndex: widgetCol("amount"),
                value: {
                  numberValue: 60,
                },
              }),
            ],
          ],
        }),
      ).toEqual({ Amount: {} });
    });

    it("holds nothing from a flush refused before it was sent", () => {
      const snapshotCase = {
        flushes: [
          [overwriteSprocket],
          [
            noteSprocket,
            writeCell({
              sheetId: widget.gid,
              rowIndex: 5,
              colIndex: widgetCol("amount"),
              value: { numberValue: 1 },
            }),
            replaceSprocket,
          ],
        ],
      } satisfies SnapshotCase;
      const host = seedHost({
        isDryRun: false,
        confirmedList: undefined,
        snapshotCase,
      });

      expect(() => runFlushes(host, snapshotCase)).toThrow();

      expect(
        host
          .sendSnapshot()
          ?.columns.map(({ writtenByRowId }) => writtenByRowId),
      ).toEqual([{ "row-1": 900 }]);
    });
  });

  it("holds a deleted column's values, head rows and position, so it can be recreated", () => {
    const { snapshot } = confirmedSend({ flushes: [[deleteNoteColumn]] });

    expect(snapshot?.columns).toEqual([
      expect.objectContaining({
        header: "Note",
        columnId: "col-note",
        colIndex: widgetCol("note"),
        ...seededColumn("note"),
      }),
    ]);
  });

  it("holds each column as it stood before the first flush that changes it", () => {
    const { snapshot } = confirmedSend({
      flushes: [
        [overwriteSprocket],
        [
          writeCell({
            sheetId: widget.gid,
            rowIndex: 5,
            colIndex: widgetCol("amount"),
            value: { numberValue: 1 },
          }),
        ],
      ],
    });

    expect(
      snapshot?.columns.map(
        ({ headValues, cellsByRowId, cellsWithoutRowId }) => ({
          headValues,
          cellsByRowId,
          cellsWithoutRowId,
        }),
      ),
    ).toEqual([seededColumn("amount")]);
  });

  it("saves a row whose blank ID the flush fills under the ID it writes", () => {
    const { snapshot } = confirmedSend({
      flushes: [[fillGizmoId, overwriteSprocket]],
      bodyRows: gizmoWithoutId,
    });

    expect(snapshot?.columns).toEqual([
      expect.objectContaining({
        header: "Amount",
        cellsByRowId: { "row-1": 1200, "row-filled": 50 },
        cellsWithoutRowId: [],
      }),
    ]);
  });

  it("leaves a row unkeyed when an ID is written to its old position after rows shift", () => {
    const insertRowAboveGizmo: GoogleRequest = {
      insertDimension: {
        range: {
          sheetId: widget.gid,
          dimension: "ROWS",
          startIndex: 5,
          endIndex: 6,
        },
      },
    };
    const { snapshot } = confirmedSend({
      flushes: [[overwriteSprocket, insertRowAboveGizmo, fillGizmoId]],
      bodyRows: gizmoWithoutId,
    });

    expect(snapshot?.columns).toEqual([
      expect.objectContaining({
        header: "Amount",
        cellsByRowId: { "row-1": 1200 },
        cellsWithoutRowId: [{ sheetRow: 6, value: 50 }],
      }),
    ]);
  });

  it("keeps an ID the flush writes off a second row when another row already holds it", () => {
    const { snapshot } = confirmedSend({
      flushes: [
        [
          overwriteSprocket,
          writeCell({
            sheetId: widget.gid,
            rowIndex: 5,
            colIndex: widgetCol("id"),
            value: { stringValue: "row-1" },
          }),
        ],
      ],
      bodyRows: gizmoWithoutId,
    });

    expect(snapshot?.columns).toEqual([
      expect.objectContaining({
        header: "Amount",
        cellsByRowId: { "row-1": 1200 },
        cellsWithoutRowId: [{ sheetRow: 6, value: 50 }],
      }),
    ]);
  });

  it("saves no blank over the ID the flush fills when it holds the ID column too", () => {
    const { snapshot } = confirmedSend({
      flushes: [
        [
          fillGizmoId,
          writeCell({
            sheetId: widget.gid,
            rowIndex: 4,
            colIndex: widgetCol("id"),
            value: { stringValue: "row-9" },
          }),
        ],
      ],
      bodyRows: gizmoWithoutId,
    });

    expect(snapshot?.columns).toEqual([
      expect.objectContaining({
        header: "ID",
        cellsByRowId: { "row-1": "row-1" },
        cellsWithoutRowId: [],
      }),
    ]);
  });

  it("leaves a held cell on a Table with no ID column to version history, saving no cell for it, as the dry run marks it", () => {
    // The Amount column, one left of where it stands with the ID column.
    const snapshotCase = {
      flushes: [
        [
          writeCell({
            sheetId: widget.gid,
            rowIndex: 4,
            colIndex: widgetCol("name"),
            value: { numberValue: 900 },
          }),
        ],
      ],
      isIdColumnDeleted: true,
    } satisfies SnapshotCase;

    const text = dryRunHeldText(snapshotCase);

    expect(text).toContain(
      [
        "Widget › Amount  the send overwrites or deletes entered data in 1 cell:",
        `  ${heldMarks.unrestorable}`,
      ].join("\n"),
    );
    const { snapshot } = confirmedSend(snapshotCase);
    expect(snapshot?.columns).toEqual([]);
    expect(snapshot?.versionHistoryItems).toEqual([
      expect.objectContaining({
        kind: "enteredData",
        cell: expect.objectContaining({ column: "Amount" }),
      }),
    ]);
  });

  it("saves a later flush's held cell under its row and column IDs once an earlier flush shifted columns", () => {
    // Gizmo's note, one column left of where the read saw it.
    const overwriteShiftedNote = writeCell({
      sheetId: widget.gid,
      rowIndex: 5,
      colIndex: widgetCol("amount"),
      value: {
        stringValue: "early",
      },
    });

    const { snapshot } = confirmedSend({
      flushes: [[deleteNameColumn], [overwriteShiftedNote]],
    });

    expect(snapshot?.columns.map(({ header }) => header)).toEqual([
      "Name",
      "Note",
    ]);
    expect(snapshot?.columns[1]).toEqual(
      expect.objectContaining({
        columnId: "col-note",
        colIndex: widgetCol("amount"),
        idColumnId: "col-id",
        ...seededColumn("note"),
        writtenByRowId: { "row-2": "early" },
      }),
    );
    expect(snapshot?.versionHistoryItems).toEqual([]);
  });

  it("saves a later flush's held cell by its row's ID once an earlier flush inserted a row, the inserted row's blank cells read fresh", () => {
    // Gizmo's amount, one row down once a row is inserted above Sprocket.
    const overwriteShiftedGizmo = writeCell({
      sheetId: widget.gid,
      rowIndex: 6,
      colIndex: widgetCol("amount"),
      value: {
        numberValue: 7,
      },
    });

    const { snapshot } = confirmedSend({
      flushes: [[insertRow(4)], [overwriteShiftedGizmo]],
    });

    expect(snapshot?.columns).toEqual([
      expect.objectContaining({
        columnId: "col-amount",
        colIndex: widgetCol("amount"),
        ...seededColumn("amount"),
        writtenByRowId: { "row-2": 7 },
      }),
    ]);
    expect(snapshot?.versionHistoryItems).toEqual([]);
  });

  it("reads fresh the head rows no read covered, and saves the column whole", () => {
    const { snapshot } = confirmedSend({
      flushes: [[overwriteSprocket]],
      isColumnIdRowUnread: true,
    });

    expect(snapshot?.columns).toEqual([
      expect.objectContaining({
        columnId: "col-amount",
        idColumnId: "col-id",
        ...seededColumn("amount"),
      }),
    ]);
  });

  it("reads fresh a later flush's held column once an earlier flush ran a findReplace, so it saves the replaced value", () => {
    const renameCog = writeCell({
      sheetId: widget.gid,
      rowIndex: 4,
      colIndex: widgetCol("name"),
      value: {
        stringValue: "Cogwheel",
      },
    });

    const { snapshot } = confirmedSend({
      flushes: [[replaceSprocket], [renameCog]],
    });

    expect(snapshot?.columns).toEqual([
      expect.objectContaining({
        columnId: "col-name",
        cellsByRowId: { "row-1": "Cog", "row-2": "Gizmo" },
      }),
    ]);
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

  it("marks the same items in the dry run's held groups unrestorable", () => {
    const groups = heldGroups(
      dryRunHeldList({ flushes: [[overwriteSprocket], [replaceSprocket]] }),
    );

    expect(groups).toEqual([
      expect.objectContaining({
        subject: { table: widget.title, column: "Amount" },
      }),
      expect.objectContaining({
        what: expect.stringContaining("Sprocket"),
        isUnrestorable: true,
      }),
    ]);
    expect(groups[0]).not.toHaveProperty("isUnrestorable");
  });

  it("marks in the dry run a held column whose column ID is blank, and a deleted column, unrestorable, but not a held cell in a flush after a column shift, as the snapshot saves it", () => {
    // Gizmo's note, one column left of where the read saw it.
    const overwriteShiftedNote = writeCell({
      sheetId: widget.gid,
      rowIndex: 5,
      colIndex: widgetCol("amount"),
      value: {
        stringValue: "early",
      },
    });
    const snapshotCase = {
      flushes: [[overwriteSprocket, deleteNameColumn], [overwriteShiftedNote]],
      blankColumnIds: ["amount"],
    } satisfies SnapshotCase;

    const text = dryRunHeldText(snapshotCase);

    expect(text).toContain(
      [
        "Widget › Amount  the send overwrites or deletes entered data in 1 cell:",
        `  ${heldMarks.unrestorable}`,
      ].join("\n"),
    );
    expect(text).toContain(
      [
        "Widget › Note  the send overwrites or deletes entered data in 1 cell:",
        `  ${heldMarks.restorable}`,
        '  row-2  ""late""  → ""early""',
      ].join("\n"),
    );
    expect(text).toContain(
      [
        "Widget › Name  the send overwrites or deletes entered data in 2 cells:",
        `  ${heldMarks.unrestorable}`,
        "  row-1  ",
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
    ).toEqual(["Amount"]);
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
        `  ${heldMarks.unrestorable}`,
      ].join("\n"),
    );
    const { snapshot } = confirmedSend(snapshotCase);
    expect(snapshot?.columns).toEqual([]);
    expect(snapshot?.versionHistoryItems.map(({ kind }) => kind)).toEqual([
      "unreadCell",
    ]);
  });

  it("keeps a column whose column-ID cell the run never read, and the send leaves it to version history when that cell is blank", () => {
    const snapshotCase = {
      flushes: [[overwriteSprocket]],
      blankColumnIds: ["amount"],
      isColumnIdRowUnread: true,
    } satisfies SnapshotCase;

    const text = dryRunHeldText(snapshotCase);

    expect(text).toContain(
      [
        "Widget › Amount  the send overwrites or deletes entered data in 1 cell:",
        `  ${heldMarks.restorable}`,
      ].join("\n"),
    );
    const { snapshot } = confirmedSend(snapshotCase);
    expect(snapshot?.columns).toEqual([]);
    expect(snapshot?.versionHistoryItems).toEqual([
      expect.objectContaining({
        kind: "enteredData",
        cell: expect.objectContaining({ column: "Amount" }),
      }),
    ]);
  });

  it("prints a column as one group when the snapshot saves its cells from flushes before and after a column shift", () => {
    // Gizmo's amount, one column left once the Name column is deleted.
    const overwriteShiftedGizmo = writeCell({
      sheetId: widget.gid,
      rowIndex: 5,
      colIndex: widgetCol("name"),
      value: {
        numberValue: 7,
      },
    });
    const snapshotCase = {
      flushes: [[overwriteSprocket, deleteNameColumn], [overwriteShiftedGizmo]],
    } satisfies SnapshotCase;

    const amountHeadings = dryRunHeldText(snapshotCase)
      .split("\n")
      .flatMap((line, index, lines) =>
        line.startsWith("Widget › Amount") ? [[line, lines[index + 1]]] : [],
      );

    expect(amountHeadings).toEqual([
      [
        "Widget › Amount  the send overwrites or deletes entered data in 2 cells:",
        `  ${heldMarks.restorable}`,
      ],
    ]);
    const { snapshot } = confirmedSend(snapshotCase);
    expect(snapshot?.columns).toEqual([
      expect.objectContaining({
        header: "Amount",
        ...seededColumn("amount"),
        writtenByRowId: { "row-1": 900, "row-2": 7 },
      }),
      expect.objectContaining({ header: "Name" }),
    ]);
    expect(snapshot?.versionHistoryItems).toEqual([]);
  });

  it("hashes the token over the unrestorable items only", () => {
    const held = dryRunHeldList({
      flushes: [[overwriteSprocket, replaceSprocket]],
    });
    const otherAmountHeld = dryRunHeldList({
      flushes: [
        [
          writeCell({
            sheetId: widget.gid,
            rowIndex: 4,
            colIndex: widgetCol("amount"),
            value: { numberValue: 7 },
          }),
          replaceSprocket,
        ],
      ],
    });
    const blankIdHeld = dryRunHeldList({
      flushes: [[overwriteSprocket, replaceSprocket]],
      blankColumnIds: ["amount"],
    });

    expect(otherAmountHeld.flushes).not.toEqual(held.flushes);
    expect(otherAmountHeld.token).toBe(held.token);
    expect(blankIdHeld.flushes).toEqual(held.flushes);
    expect(blankIdHeld.token).not.toBe(held.token);
  });

  it("snapshots a forced send's traits though the send holds no cell", () => {
    // A forced header, recorded by the live header it sent over.
    const trait: SnapshotHeaderTrait = {
      trait: "header",
      sheetGid: widget.gid,
      tabTitle: widget.title,
      table: widget.title,
      tableId: "widget-table",
      header: "Theirs",
      columnIdRowIndex: 0,
      columnId: widgetColumns.amount.columnId,
      before: "Theirs",
      after: widgetColumns.amount.header,
    };

    const { snapshot } = confirmedSend({
      flushes: [[noteSprocket]],
      plannedTraits: [trait],
    });

    expect(snapshot).toEqual({
      columns: [],
      traits: [trait],
      versionHistoryItems: [],
    });
  });

  it("takes none on a dry run", () => {
    expect(
      dryRun({ flushes: [[overwriteSprocket]] }).sendSnapshot(),
    ).toBeUndefined();
  });

  it("takes an empty one on a send with nothing held", () => {
    expect(confirmedSend({ flushes: [[noteSprocket]] }).snapshot).toEqual({
      columns: [],
      traits: [],
      versionHistoryItems: [],
    });
  });

  it("takes none on a send with no flush", () => {
    expect(confirmedSend({ flushes: [] }).snapshot).toBeUndefined();
  });
});

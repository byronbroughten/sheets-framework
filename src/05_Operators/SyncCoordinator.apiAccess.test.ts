import { Val } from "@byronbroughten/utils/val";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { HeldFlushRefusal } from "../00_Source/RawSource/HeldFlushRefusal.ts";
import { installedConfigs } from "../01_SpreadsheetSchema/configReaders/configRegister.ts";
import { type IdNameMapGeneric } from "../01_SpreadsheetSchema/configReaders/idNameMapTypes.ts";
import { type PendingAlterations } from "../01_SpreadsheetSchema/configReaders/intendedState.ts";
import { getTableTraitByName } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { expectedSheetLayout } from "../testSupport/expectedSheetLayout.ts";
import { stubLogger } from "../testSupport/fakeAppsScriptGlobals.ts";
import {
  type FakeSheetProperties,
  type FakeSheetsService,
  type FakeSheetsServiceOptions,
} from "../testSupport/fakeSheetsService.ts";
import { fakeSpreadsheet } from "../testSupport/fakeSheetsService/fakeSpreadsheet.ts";
import { type FakeTablePlacement } from "../testSupport/fakeSheetsService/fakeTables.ts";
import { fakeTableSheet } from "../testSupport/fakeSheetsService/fakeTableSheet.ts";
import { parseIdNameMapFileSource } from "./parseIdNameMapFileSource.ts";
import { SyncCoordinator, type SyncRun } from "./SyncCoordinator.ts";
import {
  columnConfigs,
  columnsByHeader,
  frame,
  itemColumns,
  itemGid,
  logIdInsertPlan,
  logSheet,
  notesGid,
  notesSheet,
  optionalNoteAlteration,
  previousItemAndLogMap,
  previousItemMap,
  runItem,
  type RunOptions,
  seedFixture,
  withTablesOf,
} from "./syncCoordinatorTestSupport.ts";

beforeEach(() => {
  stubLogger();
});

afterEach(() => {
  vi.restoreAllMocks();
});

describe("SyncCoordinator.run API access", () => {
  function notesSheetAt(startRowIndex?: number): FakeSheetProperties {
    return fakeTableSheet.build({
      sheetId: notesGid,
      title: "Notes",
      tableId: "notes",
      name: "Desk Notes",
      columnConfigs: columnsByHeader({ headers: ["Note", "Owner"] }),
      columnNames: ["Note", "Owner"],
      bodyRows: [{}],
      startRowIndex,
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

  function tableRow(
    grid: FakeSheetsService["grid"],
    { sheetGid, sheetRowIndex }: { sheetGid: number; sheetRowIndex: number },
  ): unknown[] {
    return (grid.sheet(sheetGid).values()[sheetRowIndex] ?? []).slice(
      expectedSheetLayout.startTableColIndex,
    );
  }

  interface IdColumnSecond {
    sheetGid: number;
    idPrefix: string;
    headers: readonly string[]; // The Table's other columns.
  }

  function expectIdHeadRowsSecond(
    grid: FakeSheetsService["grid"],
    { sheetGid, idPrefix, headers }: IdColumnSecond,
  ): void {
    const { tableHeaderRowIndex, colIdRowIndex, actionRowIndex } =
      expectedSheetLayout;
    const [headerRow, columnIdRow, actionRow] = [
      tableHeaderRowIndex,
      colIdRowIndex,
      actionRowIndex,
    ].map((sheetRowIndex) => tableRow(grid, { sheetGid, sheetRowIndex }));
    const [first, ...rest] = headers;
    expect(headerRow).toEqual([first, "ID", ...rest]);
    expect(columnIdRow?.[1]).toMatch(new RegExp(`^c:${idPrefix}:`));
    expect(actionRow?.[1]).toBe(false);
  }

  // Where sync puts an added ID column: second in a Table at the expected origin.
  const addedIdSheetCol = expectedSheetLayout.startTableColIndex + 1;

  function hiddenColumnsByTab(
    grid: FakeSheetsService["grid"],
  ): Record<string, number[]> {
    return Object.fromEntries(
      grid
        .sheetTitles()
        .map((title) => [title, grid.sheetByTitle(title).hiddenColumnIndexes]),
    );
  }

  function liveColumns(
    { sheets }: FakeSheetsService,
    tableId: string,
  ): GoogleAppsScript.Sheets.Schema.TableColumnProperties[] {
    const table = (sheets.Spreadsheets.get("").sheets ?? [])
      .flatMap(({ tables }) => tables ?? [])
      .find((candidate) => candidate.tableId === tableId);
    return Val.assert(table?.columnProperties, `the columns of ${tableId}`);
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
    tables: { deskNotes: { hasApiAccess: true } },
  } as PendingAlterations;

  it("grants API access on a send, writing the Table's column IDs and taking it into the configs", () => {
    const { grid } = seedFixture({ extraSheets: [notesSheetAt()] });

    const { result, files } = runNotes({ isSending: true, alterations: grant });

    const emitted = Val.assert(files, "emitted files");
    const columnIds =
      grid.sheet(notesGid).values()[expectedSheetLayout.colIdRowIndex] ?? [];
    expect(columnIds).toHaveLength(3);
    for (const columnId of columnIds) expect(columnId).toMatch(/^c:dnt:/);
    expect(emitted.tableConfigs).toContain('"deskNotes": { "tableId": "notes"');
    expect(
      parseIdNameMapFileSource(emitted.idNameMap).tables.notes?.columns,
    ).toEqual({
      note: columnIds[0],
      id: columnIds[1],
      owner: columnIds[2],
    });
    expect(emitted.alterations).toContain("makePendingAlterations({})");
    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      landed: expect.arrayContaining([
        {
          kind: "send",
          subject: { table: "deskNotes", path: "hasApiAccess" },
          what: "set to true",
        },
      ]),
    });
  });

  it("grants API access beside another Table's header rename in one send, taking the granted Table into the configs with its column IDs", () => {
    const { grid } = seedFixture({ extraSheets: [notesSheetAt()] });

    const { result, files } = runNotes({
      isSending: true,
      alterations: {
        tables: {
          deskNotes: { hasApiAccess: true },
          item: { columns: { optionalNote: { header: "Remark" } } },
        },
      } as PendingAlterations,
    });

    const emitted = Val.assert(files, "emitted files");
    const columnIds =
      grid.sheet(notesGid).values()[expectedSheetLayout.colIdRowIndex] ?? [];
    expect(columnIds).toHaveLength(3);
    expect(emitted.tableConfigs).toContain('"deskNotes": { "tableId": "notes"');
    const emittedTables = parseIdNameMapFileSource(emitted.idNameMap).tables;
    expect(emittedTables.notes?.columns).toEqual({
      note: columnIds[0],
      id: columnIds[1],
      owner: columnIds[2],
    });
    expect(emittedTables.item?.columns).toMatchObject({
      remark: itemColumns.optionalNote.columnId,
    });
    expect(result).toMatchObject({ outcome: { kind: "sent" } });
  });

  it("plans a grant on a dry run, writing nothing and leaving the Table out of the configs", () => {
    const { grid, batchUpdateCount } = seedFixture({
      extraSheets: [notesSheetAt()],
    });

    const { result, files } = runNotes({
      isSending: false,
      alterations: grant,
    });

    const emitted = Val.assert(files, "emitted files");
    expect(batchUpdateCount()).toBe(0);
    expect(
      grid.sheet(notesGid).values()[expectedSheetLayout.colIdRowIndex],
    ).toEqual(["", ""]);
    expect(emitted.tableConfigs).not.toContain('"deskNotes"');
    expect(result).toMatchObject({
      outcome: { kind: "ready" },
      plan: [
        {
          subject: { table: "deskNotes", path: "hasApiAccess" },
          what: "set to true",
        },
        {
          subject: { table: "deskNotes", column: "id" },
          what: "insert, second in the Table",
        },
        {
          subject: { table: "deskNotes", column: "id" },
          what: "fill 1 blank ID",
        },
      ],
    });
  });

  it("refuses any other entry on a Table being granted before reading, and lets other Tables' entries share the run", () => {
    const service = seedFixture({ extraSheets: [notesSheetAt()] });

    const { result, files } = runNotes({
      isSending: true,
      alterations: {
        tables: {
          deskNotes: {
            hasApiAccess: true,
            columns: { note: { canBeEmpty: true } },
          },
          ...optionalNoteAlteration.tables,
        },
      } as PendingAlterations,
    });

    expect(files).toBeUndefined();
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

  it("refuses an entry on a Table without API access before reading, unless it is a grant", () => {
    const service = seedFixture({ extraSheets: [notesSheetAt()] });

    const { result, files } = runNotes({
      isSending: true,
      alterations: {
        tables: {
          deskNotes: { columns: { note: { canBeEmpty: true } } },
        },
      } as PendingAlterations,
    });

    expect(files).toBeUndefined();
    expect(service.getCalls).toEqual([]);
    expect(result).toMatchObject({
      outcome: { kind: "refused" },
      refusals: [
        {
          kind: "noApiAccess",
          table: "deskNotes",
          path: "note.canBeEmpty",
        },
      ],
    });
  });

  it("stops a grant on a Table that can't take head rows on row 4, naming it, and writes nothing", () => {
    const { grid, batchUpdateCount } = seedFixture({
      extraSheets: [notesSheetAt(expectedSheetLayout.tableHeaderRowIndex + 2)],
    });
    const before = grid.sheet(notesGid).values();

    const { result, files } = runNotes({ isSending: true, alterations: grant });

    const emitted = Val.assert(files, "emitted files");
    expect(batchUpdateCount()).toBe(0);
    expect(grid.sheet(notesGid).values()).toEqual(before);
    expect(emitted.tableConfigs).not.toContain('"deskNotes"');
    expect(emitted.alterations).toBeUndefined();
    expect(result).toMatchObject({
      outcome: { kind: "stopped" },
      landed: [],
      stops: [
        {
          kind: "headRows",
          table: "deskNotes",
          tab: "Notes",
          headerRow: expectedSheetLayout.tableHeaderRowIndex + 3,
        },
      ],
    });
  });

  describe("a grant on a Table without an ID column", () => {
    const bodyRows = [
      { Name: "First", Note: "Call back", Owner: "Ann" },
      { Name: "Second", Note: "Send quote", Owner: "Bo" },
    ];

    function notesSheetWith({
      headers,
      columnIds = [],
      rows = bodyRows,
    }: {
      headers: readonly string[];
      columnIds?: readonly string[];
      rows?: readonly Record<string, string>[];
    }): FakeSheetProperties {
      return fakeTableSheet.build({
        sheetId: notesGid,
        title: "Notes",
        tableId: "notes",
        name: "Desk Notes",
        columnConfigs: columnsByHeader({ headers, columnIds }),
        columnNames: headers,
        bodyRows: rows,
        actionRowCells: {},
      });
    }

    function notesRow(
      grid: FakeSheetsService["grid"],
      sheetRowIndex: number,
    ): unknown[] {
      return tableRow(grid, { sheetGid: notesGid, sheetRowIndex });
    }

    function notesBody(grid: FakeSheetsService["grid"]): unknown[][] {
      return bodyRows.map((_, rowIndex) =>
        notesRow(grid, expectedSheetLayout.topDataRowIndex + rowIndex),
      );
    }

    function expectIdColumnSecond(
      grid: FakeSheetsService["grid"],
      headers: readonly string[],
    ): void {
      expectIdHeadRowsSecond(grid, {
        sheetGid: notesGid,
        idPrefix: "dnt",
        headers,
      });
      for (const [rowIndex, row] of notesBody(grid).entries()) {
        expect(row[1]).toMatch(/^r:dnt:/);
        const otherCells = [row[0], ...row.slice(2)];
        const bodyRow: Record<string, string> = bodyRows[rowIndex] ?? {};
        expect(otherCells).toEqual(headers.map((header) => bodyRow[header]));
      }
    }

    it.each([
      ["whose first column is Name", ["Name", "Note", "Owner"]],
      ["with no Name column", ["Note", "Owner"]],
      ["whose Name column isn't first", ["Note", "Name", "Owner"]],
    ])(
      "inserts a filled ID column second on a Table %s, in the same send, and the configs take it",
      (_, headers) => {
        const { grid } = seedFixture({
          extraSheets: [notesSheetWith({ headers })],
        });

        const { result, files } = runNotes({
          isSending: true,
          alterations: grant,
        });

        const emitted = Val.assert(files, "emitted files");
        expectIdColumnSecond(grid, headers);
        expect(hiddenColumnsByTab(grid)).toEqual({
          Item: [],
          Notes: [addedIdSheetCol],
        });
        const idColumnId = notesRow(grid, expectedSheetLayout.colIdRowIndex)[1];
        expect(emitted.tableConfigs).toMatch(
          /"deskNotes": \{[^}]*"hasIdColumn": true/,
        );
        expect(
          parseIdNameMapFileSource(emitted.idNameMap).tables.notes?.columns?.id,
        ).toBe(idColumnId);
        expect(emitted.columnConfigs).toContain(
          '"actionRowCell": {"kind":"checkbox"}',
        );
        expect(result).toMatchObject({
          outcome: { kind: "sent" },
          landed: expect.arrayContaining([
            expect.objectContaining({
              subject: { table: "deskNotes", column: "id" },
              what: "insert, second in the Table",
            }),
            expect.objectContaining({
              subject: { table: "deskNotes", column: "id" },
              what: expect.stringMatching(/^fill 2 blank IDs: r:dnt:/),
            }),
          ]),
        });
      },
    );

    it("gives the new ID column the text type, keeping the other columns' types and dropdown rules", () => {
      const dropdown = fakeTableSheet.build({
        sheetId: notesGid,
        title: "Notes",
        tableId: "notes",
        name: "Desk Notes",
        columnConfigs: columnsByHeader({ headers: ["Name", "Note", "Owner"] }),
        columnNames: ["Name", "Note", "Owner"],
        bodyRows,
        actionRowCells: {},
        columnTypes: { 1: "DROPDOWN", 2: "TEXT" },
        columnValidationConditionTypes: { 1: "ONE_OF_LIST" },
        columnValidationValues: { 1: ["Call back", "Send quote"] },
      });
      const service = seedFixture({
        extraSheets: [dropdown],
        service: {
          dropdownStyleReset: "allow",
          hasMaskedColumnProperties: true,
        },
      });

      runNotes({ isSending: true, alterations: grant });

      const columns = liveColumns(service, "notes");
      expect(columns.map(({ columnName }) => columnName)).toEqual([
        "Name",
        "ID",
        "Note",
        "Owner",
      ]);
      expect(columns.map(({ columnType }) => columnType)).toEqual([
        undefined,
        "TEXT",
        "DROPDOWN",
        "TEXT",
      ]);
      expect(columns[2]?.dataValidationRule?.condition).toEqual({
        type: "ONE_OF_LIST",
        values: [
          { userEnteredValue: "Call back" },
          { userEnteredValue: "Send quote" },
        ],
      });
    });

    it("resends a dropdown's rule as Sheets holds it by then, not as the run first read it", () => {
      let flushCount = 0;
      const dropdown = fakeTableSheet.build({
        sheetId: notesGid,
        title: "Notes",
        tableId: "notes",
        name: "Desk Notes",
        columnConfigs: columnsByHeader({ headers: ["Name", "Note"] }),
        columnNames: ["Name", "Note"],
        bodyRows: [{ Name: "First", Note: "Before" }],
        actionRowCells: {},
        columnTypes: { 1: "DROPDOWN" },
        columnValidationConditionTypes: { 1: "ONE_OF_LIST" },
        columnValidationValues: { 1: ["Before"] },
      });
      const service = seedFixture({
        extraSheets: [dropdown],
        service: {
          dropdownStyleReset: "allow",
          hasMaskedColumnProperties: true,
          // Sheets rewriting the rule once the run's first flush lands, as a rename of what it reads would.
          afterEachBatchUpdate(spreadsheet) {
            flushCount += 1;
            if (flushCount > 1) return;
            const { table } = fakeSpreadsheet.table(spreadsheet, "notes");
            for (const values of Object.values(
              table.columnValidationValues ?? {},
            )) {
              values.splice(0, values.length, "After");
            }
          },
        },
      });

      runNotes({ isSending: true, alterations: grant });

      expect(
        liveColumns(service, "notes")[2]?.dataValidationRule?.condition?.values,
      ).toEqual([{ userEnteredValue: "After" }]);
    });

    it.each([
      ["a dry run", false],
      ["a send", true],
    ])(
      "lists the dropdowns typing the new ID column resets on %s's insert line",
      (_, isSending) => {
        seedFixture({
          extraSheets: [
            fakeTableSheet.build({
              sheetId: notesGid,
              title: "Notes",
              tableId: "notes",
              name: "Desk Notes",
              columnConfigs: columnsByHeader({ headers: ["Name", "Note"] }),
              columnNames: ["Name", "Note"],
              bodyRows: [{ Name: "First", Note: "Before" }],
              actionRowCells: {},
              columnTypes: { 1: "DROPDOWN" },
              columnValidationConditionTypes: { 1: "ONE_OF_LIST" },
              columnValidationValues: { 1: ["Before"] },
            }),
          ],
          service: {
            dropdownStyleReset: "allow",
            hasMaskedColumnProperties: true,
          },
        });

        const { result } = SyncCoordinator.init().run({
          isSending,
          intendedState: { alterations: grant },
          previousIdNameMap: previousMapWithNotes(),
          forcedTraits: [],
          frame,
          dropdownStyleReset: "allow",
        });

        expect("plan" in result ? result.plan : result).toEqual(
          expect.arrayContaining([
            expect.objectContaining({
              what: "insert, second in the Table",
              effects: [
                { kind: "dropdownReset", columns: ["note"], setting: "allow" },
              ],
            }),
          ]),
        );
      },
    );

    it.each([
      ["the fill's", 3],
      ["the text type's", 4],
    ])(
      "says the new ID column may lack its text type where a send stops at %s flush",
      (_, stoppedFlush) => {
        let flushCount = 0;
        seedFixture({
          extraSheets: [notesSheetWith({ headers: ["Name", "Note", "Owner"] })],
          service: {
            beforeEachBatchUpdate() {
              flushCount += 1;
              if (flushCount !== stoppedFlush) return;
              throw new HeldFlushRefusal({
                kind: "uncovered",
                landedFlushes: stoppedFlush - 1,
                flushCount: undefined,
              });
            },
          },
        });

        const { result } = runNotes({ isSending: true, alterations: grant });

        expect(result).toMatchObject({
          notices: [{ kind: "idColumnUntyped", table: "deskNotes" }],
        });
      },
    );

    it("sends the new ID column's text type on a dry run whose host withholds", () => {
      const service = seedFixture({
        extraSheets: [notesSheetWith({ headers: ["Name", "Note", "Owner"] })],
        service: { isDryRun: true },
      });
      const batchUpdate = vi.spyOn(service.sheets.Spreadsheets, "batchUpdate");

      const { result } = SyncCoordinator.init().run({
        isSending: false,
        intendedState: { alterations: grant },
        previousIdNameMap: previousMapWithNotes(),
        forcedTraits: [],
        frame,
        isHostWithholding: true,
      });

      expect(result).toMatchObject({ outcome: { kind: "ready" } });
      const columnSends = batchUpdate.mock.calls
        .flatMap(([resource]) => resource.requests ?? [])
        .flatMap(
          ({ updateTable }) => updateTable?.table?.columnProperties ?? [],
        );
      expect(columnSends).toMatchObject([
        { columnName: "Name" },
        { columnName: "ID", columnType: "TEXT" },
        { columnName: "Note" },
        { columnName: "Owner" },
      ]);
    });

    it("appends the ID column to a one-column Table, as its second", () => {
      const rows = [{ Note: "Call back" }];
      const service = seedFixture({
        extraSheets: [
          notesSheetWith({ headers: ["Note"], columnIds: [], rows }),
        ],
      });
      const { grid } = service;

      runNotes({ isSending: true, alterations: grant });

      expect(
        liveColumns(service, "notes").map(({ columnType }) => columnType),
      ).toEqual([undefined, "TEXT"]);

      expect(notesRow(grid, expectedSheetLayout.tableHeaderRowIndex)).toEqual([
        "Note",
        "ID",
      ]);
      expect(notesRow(grid, expectedSheetLayout.topDataRowIndex)).toEqual([
        "Call back",
        expect.stringMatching(/^r:dnt:/),
      ]);
      expect(hiddenColumnsByTab(grid)).toEqual({
        Item: [],
        Notes: [addedIdSheetCol],
      });
    });

    it("inserts and hides nothing on a Table that already has an ID column, leaving its IDs unchanged", () => {
      const rows = [
        { Note: "Call back", ID: "r:dnt:aaaaaaa", Owner: "Ann" },
        { Note: "Send quote", ID: "r:dnt:bbbbbbb", Owner: "Bo" },
      ];
      const { grid } = seedFixture({
        extraSheets: [
          notesSheetWith({
            headers: ["Note", "ID", "Owner"],
            columnIds: [],
            rows,
          }),
        ],
      });

      const { result } = runNotes({ isSending: true, alterations: grant });

      expect(notesRow(grid, expectedSheetLayout.tableHeaderRowIndex)).toEqual([
        "Note",
        "ID",
        "Owner",
      ]);
      expect(notesBody(grid)).toEqual([
        ["Call back", "r:dnt:aaaaaaa", "Ann"],
        ["Send quote", "r:dnt:bbbbbbb", "Bo"],
      ]);
      expect(hiddenColumnsByTab(grid)).toEqual({ Item: [], Notes: [] });
      expect("landed" in result ? result.landed : []).not.toContainEqual(
        expect.objectContaining({ what: "insert, second in the Table" }),
      );
    });

    it("lists the insert and its fill in a dry run's plan, writing nothing", () => {
      const { grid, batchUpdateCount } = seedFixture({
        extraSheets: [notesSheetWith({ headers: ["Name", "Note", "Owner"] })],
      });
      const before = grid.sheet(notesGid).values();

      const { result } = runNotes({ isSending: false, alterations: grant });

      expect(batchUpdateCount()).toBe(0);
      expect(grid.sheet(notesGid).values()).toEqual(before);
      expect(result).toMatchObject({
        outcome: { kind: "ready" },
        plan: [
          {
            subject: { table: "deskNotes", path: "hasApiAccess" },
            what: "set to true",
          },
          {
            subject: { table: "deskNotes", column: "id" },
            what: "insert, second in the Table",
          },
          {
            subject: { table: "deskNotes", column: "id" },
            what: "fill 2 blank IDs",
          },
        ],
      });
    });

    describe("beside another Table on its tab", () => {
      const headers = ["Note", "Owner"];
      // Leaves the lower Table's head rows clear of Desk Notes.
      const lowerHeaderRowIndex = expectedSheetLayout.topDataRowIndex + 10;
      const notHidden = {
        kind: "idColumnNotHidden",
        table: "deskNotes",
        sharedWith: ["oldNotes"],
      };

      function seedBeside(
        placement: FakeTablePlacement,
        service: Omit<FakeSheetsServiceOptions, "sheets"> = {},
      ): FakeSheetsService {
        const other = fakeTableSheet.build({
          sheetId: notesGid,
          title: "Notes",
          tableId: "oldNotes",
          name: "Old Notes",
          columnConfigs: columnsByHeader({ headers }),
          columnNames: headers,
          bodyRows: [{ Note: "Archive" }],
          ...placement,
        });
        const tab = withTablesOf({ tab: notesSheetWith({ headers }), other });
        return seedFixture({ extraSheets: [tab], service });
      }

      it("inserts and fills the ID column on a send but leaves its sheet column visible where the other Table covers it, naming both Tables", () => {
        const { grid } = seedBeside({ startRowIndex: lowerHeaderRowIndex });

        const { result } = runNotes({ isSending: true, alterations: grant });

        expectIdColumnSecond(grid, headers);
        expect(hiddenColumnsByTab(grid)).toEqual({ Item: [], Notes: [] });
        expect(result).toMatchObject({
          outcome: { kind: "sent" },
          notices: [notHidden],
        });
      });

      it("gives the notice on a dry run whose host withholds", () => {
        seedBeside({ startRowIndex: lowerHeaderRowIndex }, { isDryRun: true });

        const { result } = SyncCoordinator.init().run({
          isSending: false,
          intendedState: { alterations: grant },
          previousIdNameMap: previousMapWithNotes(),
          forcedTraits: [],
          frame,
          isHostWithholding: true,
        });

        expect(result).toMatchObject({
          outcome: { kind: "ready" },
          notices: [notHidden],
        });
      });

      it("hides the sheet column where the other Table sits wholly right of it", () => {
        const { grid } = seedBeside({
          startColumnIndex: addedIdSheetCol + headers.length + 1,
        });

        const { result } = runNotes({ isSending: true, alterations: grant });

        expect(hiddenColumnsByTab(grid)).toEqual({
          Item: [],
          Notes: [addedIdSheetCol],
        });
        expect(result).toMatchObject({
          outcome: { kind: "sent" },
          notices: [],
        });
      });
    });
  });

  describe("a kept API-access Table without an ID column", () => {
    const logGid = getTableTraitByName("log", "sheetGid");
    const logIdPrefix = getTableTraitByName("log", "idPrefix");
    const logHeaders = Object.values(columnConfigs.log).map(
      ({ header }) => header,
    );

    function unhideRequest({
      sheetId,
      columnIndex,
    }: {
      sheetId: number;
      columnIndex: number;
    }): GoogleAppsScript.Sheets.Schema.Request {
      return {
        updateDimensionProperties: {
          range: {
            sheetId,
            dimension: "COLUMNS",
            startIndex: columnIndex,
            endIndex: columnIndex + 1,
          },
          properties: { hiddenByUser: false },
          fields: "hiddenByUser",
        },
      };
    }

    function runLog({
      isSending,
      previousIdNameMap = previousItemAndLogMap(),
    }: {
      isSending: boolean;
      previousIdNameMap?: IdNameMapGeneric;
    }): SyncRun {
      return SyncCoordinator.init().run({
        isSending,
        intendedState: { alterations: {} },
        previousIdNameMap,
        forcedTraits: [],
        frame,
      });
    }

    it("inserts a filled ID column second on a send with no alterations, and the configs take it, leaving a Table without API access as it is", () => {
      const { grid } = seedFixture({
        extraSheets: [logSheet("=1"), notesSheet()],
      });
      const notesBefore = grid.sheet(notesGid).values();

      const { result, files } = runLog({ isSending: true });

      expectIdHeadRowsSecond(grid, {
        sheetGid: logGid,
        idPrefix: logIdPrefix,
        headers: logHeaders,
      });
      const topRow = tableRow(grid, {
        sheetGid: logGid,
        sheetRowIndex: expectedSheetLayout.topDataRowIndex,
      });
      expect(topRow[1]).toMatch(new RegExp(`^r:${logIdPrefix}:`));
      expect(grid.sheet(notesGid).values()).toEqual(notesBefore);
      expect(hiddenColumnsByTab(grid)).toEqual({
        Item: [],
        Log: [addedIdSheetCol],
        Notes: [],
      });
      expect(Val.assert(files, "emitted files").tableConfigs).toMatch(
        /"log": \{[^}]*"hasIdColumn": true/,
      );
      expect(result).toMatchObject({ outcome: { kind: "sent" }, notices: [] });
    });

    it("leaves the column visible on a send after a person unhid it", () => {
      const { grid, sheets } = seedFixture({ extraSheets: [logSheet("=1")] });
      const { files } = runLog({ isSending: true });
      expect(hiddenColumnsByTab(grid)).toEqual({
        Item: [],
        Log: [addedIdSheetCol],
      });
      sheets.Spreadsheets.batchUpdate(
        {
          requests: [
            unhideRequest({ sheetId: logGid, columnIndex: addedIdSheetCol }),
          ],
        },
        "",
      );

      const { result } = runLog({
        isSending: true,
        previousIdNameMap: parseIdNameMapFileSource(
          Val.assert(files, "emitted files").idNameMap,
        ),
      });

      expect(result).toMatchObject({ outcome: { kind: "sent" } });
      expect(hiddenColumnsByTab(grid)).toEqual({ Item: [], Log: [] });
    });

    it("lists the insert and its fill in a bare run's plan, writing nothing", () => {
      const { grid, batchUpdateCount } = seedFixture({
        extraSheets: [logSheet("=1")],
      });
      const before = grid.sheet(logGid).values();

      const { result } = runLog({ isSending: false });

      expect(batchUpdateCount()).toBe(0);
      expect(grid.sheet(logGid).values()).toEqual(before);
      expect(result).toMatchObject({
        outcome: { kind: "ready" },
        plan: logIdInsertPlan,
        notices: [],
      });
    });

    describe("recorded as a companion", () => {
      // The previous configs as a send that paired Log with Item left them.
      beforeEach(() => {
        const { tableConfigs } = installedConfigs();
        // Read before the spy goes on, which would answer the spread.
        const { log } = tableConfigs;
        vi.spyOn(tableConfigs, "log", "get").mockReturnValue({
          ...log,
          anchorTableId: getTableTraitByName("item", "tableId"),
        } as typeof log);
      });

      it("inserts no ID column on a send and gives no ID-column notice, and the configs record none", () => {
        const { grid } = seedFixture({ extraSheets: [logSheet("=1")] });
        const before = grid.sheet(logGid).values();

        const { result, files } = runLog({ isSending: true });

        expect(grid.sheet(logGid).values()).toEqual(before);
        expect(hiddenColumnsByTab(grid)).toEqual({ Item: [], Log: [] });
        expect(Val.assert(files, "emitted files").tableConfigs).toMatch(
          /"log": \{[^}]*"hasIdColumn": false/,
        );
        expect(result).toMatchObject({
          outcome: { kind: "sent" },
          notices: [],
        });
      });

      it("lists no insert or fill in a bare run's plan", () => {
        seedFixture({ extraSheets: [logSheet("=1")] });

        const { result } = runLog({ isSending: false });

        expect(result).toMatchObject({
          outcome: { kind: "ready" },
          notices: [],
        });
        expect("plan" in result ? result.plan : []).not.toContainEqual(
          expect.objectContaining({ subject: { table: "log", column: "id" } }),
        );
      });
    });
  });

  describe("an API-access Table whose ID column a person deleted", () => {
    const { id: _id, ...keptColumns } = itemColumns;
    const idColumnGone = { kind: "idColumnGone", table: "item" };

    function seedWithoutIdColumn(
      service: Omit<FakeSheetsServiceOptions, "sheets"> = {},
    ): FakeSheetsService {
      return seedFixture({
        item: {
          columnNames: Object.keys(keptColumns),
          bodyRows: [{ optionalNote: "first" }, { optionalNote: "second" }],
          actionRowCells: {},
        },
        service,
      });
    }

    it("adds a filled ID column back second on a send, and reports the old row IDs gone", () => {
      const { grid } = seedWithoutIdColumn();

      const { result, files } = runItem({ isSending: true });

      expectIdHeadRowsSecond(grid, {
        sheetGid: itemGid,
        idPrefix: "itm",
        headers: Object.values(keptColumns).map(({ header }) => header),
      });
      const rowIds = [0, 1].map(
        (rowIndex) =>
          tableRow(grid, {
            sheetGid: itemGid,
            sheetRowIndex: expectedSheetLayout.topDataRowIndex + rowIndex,
          })[1],
      );
      expect(rowIds).toEqual([
        expect.stringMatching(/^r:itm:/),
        expect.stringMatching(/^r:itm:/),
      ]);
      expect(new Set(rowIds).size).toBe(2);
      expect(hiddenColumnsByTab(grid)).toEqual({ Item: [addedIdSheetCol] });
      expect(Val.assert(files, "emitted files").tableConfigs).toMatch(
        /"item": \{[^}]*"hasIdColumn": true/,
      );
      expect(result).toMatchObject({
        outcome: { kind: "sent" },
        notices: [idColumnGone],
      });
    });

    it("gives the added-back ID column the text type, keeping a header renamed in the same send", () => {
      const service = seedWithoutIdColumn();

      const { result } = runItem({
        isSending: true,
        alterations: {
          tables: { item: { columns: { optionalNote: { header: "Remark" } } } },
        },
      });

      expect(result).toMatchObject({ outcome: { kind: "sent" } });
      const columns = liveColumns(service, "item");
      expect(columns[1]).toMatchObject({
        columnName: "ID",
        columnType: "TEXT",
      });
      expect(columns.map(({ columnName }) => columnName)).toContain("Remark");
    });

    it("runs a withheld dry run that also retypes another of the Table's columns", () => {
      seedWithoutIdColumn({ isDryRun: true });

      const { result } = SyncCoordinator.init().run({
        isSending: false,
        intendedState: {
          alterations: {
            tables: {
              item: {
                columns: {
                  optionalNote: { columnType: { type: "TEXT", rule: null } },
                },
              },
            },
          },
        },
        previousIdNameMap: previousItemMap(),
        // The fixture's sheet holds no column types, unlike its configs.
        forcedTraits: [
          { table: "item", column: "optionalNote", trait: "columnType" },
        ],
        frame,
        isHostWithholding: true,
      });

      expect(result).toMatchObject({ outcome: { kind: "ready" } });
    });

    it("lists the insert and the notice on a bare run, writing nothing and keeping the configs' record of the column", () => {
      const { grid, batchUpdateCount } = seedWithoutIdColumn();
      const before = grid.sheet(itemGid).values();

      const { result, files } = runItem({ isSending: false });

      expect(batchUpdateCount()).toBe(0);
      expect(grid.sheet(itemGid).values()).toEqual(before);
      expect(result).toMatchObject({
        outcome: { kind: "ready" },
        plan: [
          {
            subject: { table: "item", column: "id" },
            what: "insert, second in the Table",
          },
          {
            subject: { table: "item", column: "id" },
            what: "fill 2 blank IDs",
          },
        ],
        notices: [idColumnGone],
      });
      // The next run tells a deleted ID column from a missing one by this.
      expect(Val.assert(files, "emitted files").tableConfigs).toMatch(
        /"item": \{[^}]*"hasIdColumn": true/,
      );
    });

    it("gives the notice on a send after a bare run dropped the column from the configs", () => {
      vi.spyOn(columnConfigs, "item", "get").mockReturnValue(
        keptColumns as typeof itemColumns,
      );
      seedWithoutIdColumn();

      const { result } = runItem({ isSending: true });

      expect(result).toMatchObject({
        outcome: { kind: "sent" },
        notices: [idColumnGone],
      });
    });

    it("gives no notice when the ID column is still there under another header", () => {
      seedFixture({
        item: { columns: { id: { ...itemColumns.id, header: "Key" } } },
      });

      const { result } = runItem({ isSending: false });

      expect(result).toMatchObject({ notices: [] });
    });
  });

  it("revokes API access on a send, dropping the Table from the configs without deleting it", () => {
    const { grid, batchUpdateCount } = seedFixture();
    const before = grid.sheet(itemGid).values();

    const { result, files } = runItem({
      isSending: true,
      alterations: { tables: { item: { hasApiAccess: false } } },
    });

    const emitted = Val.assert(files, "emitted files");
    expect(batchUpdateCount()).toBe(0);
    expect(grid.sheet(itemGid).values()).toEqual(before);
    expect(emitted.tableConfigs).not.toContain('"item"');
    expect(emitted.columnConfigs).not.toContain('"item"');
    expect(parseIdNameMapFileSource(emitted.idNameMap).tables.item).toEqual({
      name: "item",
      sheetGid: itemGid,
    });
    expect(emitted.alterations).toContain("makePendingAlterations({})");
    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      landed: [
        {
          kind: "send",
          subject: { table: "item", path: "hasApiAccess" },
          what: "set to false",
        },
      ],
    });
  });
});

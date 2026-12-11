import { Val } from "@byronbroughten/utils/val";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { SheetIndex } from "../00_Source/RawSource/SheetIndex.ts";
import {
  BraceFormula,
  type RuleLayout,
} from "../01_SpreadsheetSchema/configReaders/BraceFormula.ts";
import { type PendingAlterations } from "../01_SpreadsheetSchema/configReaders/intendedState.ts";
import { stubLogger } from "../testSupport/fakeAppsScriptGlobals.ts";
import {
  type FakeSheetsService,
  stubSheetsService,
} from "../testSupport/fakeSheetsService.ts";
import {
  itemColumns,
  itemGid,
  itemSheet,
  noteColIndex,
  runItem,
} from "./syncCoordinatorTestSupport.ts";

type SheetsRule = GoogleAppsScript.Sheets.Schema.ConditionalFormatRule;
type GridRange = GoogleAppsScript.Sheets.Schema.GridRange;

beforeEach(() => {
  stubLogger();
});

afterEach(() => {
  vi.restoreAllMocks();
});

describe("SyncCoordinator.run rules after a column insert, append, delete or move", () => {
  const sheet = itemSheet({
    bodyRows: [{ id: "r:itm:one" }, { id: "r:itm:two" }, { id: "r:itm:three" }],
  });
  const itemTable = Val.assert(sheet.tables?.[0], "the Item Table");
  const firstColIndex = Val.assert(itemTable.startColumnIndex, "first col");
  const headerRowIndex = Val.assert(itemTable.startRowIndex, "header row");
  const endRowIndex = Val.assert(itemTable.endRowIndex, "end row");
  const columnNames = Object.keys(itemColumns);
  const countColIndex = columnNames.indexOf("requiredCount");
  const lastColumn = Val.assert(columnNames.at(-1), "last column");
  // Right of both changes, so the fake leaves its anchored reference on the column's old letter.
  const wholeTableFormula = `=\${@${lastColumn}}=""`;
  const countFormula = `=\${@requiredCount}=""`;

  function layoutOf(names: string[]): RuleLayout {
    return {
      headerTopLeft: {
        rowIndex: SheetIndex.row(headerRowIndex),
        colIndex: SheetIndex.col(firstColIndex),
      },
      endRowIndex: SheetIndex.row(endRowIndex),
      columnNamesLeftToRight: names,
    };
  }

  function rangeOver({
    colOffset,
    width,
  }: {
    colOffset: number;
    width: number;
  }): GridRange {
    return {
      sheetId: itemGid,
      startRowIndex: headerRowIndex + 1,
      endRowIndex,
      startColumnIndex: firstColIndex + colOffset,
      endColumnIndex: firstColIndex + colOffset + width,
    };
  }

  function formulaRule(range: GridRange, formula: string): SheetsRule {
    return {
      ranges: [range],
      booleanRule: {
        condition: {
          type: "CUSTOM_FORMULA",
          values: [{ userEnteredValue: formula }],
        },
        format: { backgroundColor: { red: 1, green: 0, blue: 0 } },
      },
    };
  }

  // Over every column, so the fake replays it across the change point.
  function wholeTableRule(names: string[]): SheetsRule {
    return formulaRule(
      rangeOver({ colOffset: 0, width: names.length }),
      BraceFormula.compileForRule({
        tableKey: "item",
        formula: wholeTableFormula,
        layout: layoutOf(names),
      }),
    );
  }

  // Left of the count column, reading it: unless the rule goes first, the delete leaves it naming the column that moves in.
  const countReadingRule = formulaRule(
    rangeOver({ colOffset: noteColIndex, width: 1 }),
    BraceFormula.compileForRule({
      tableKey: "item",
      formula: countFormula,
      layout: layoutOf(columnNames),
    }),
  );
  const countOnlyRule = formulaRule(
    rangeOver({ colOffset: countColIndex, width: 1 }),
    "=TRUE",
  );
  // From the header row, so it has no brace form.
  const handDrawnRule = formulaRule(
    {
      ...rangeOver({ colOffset: noteColIndex, width: 1 }),
      startRowIndex: headerRowIndex,
    },
    "=TRUE",
  );
  const countReadingHandle = `optionalNote | ${countFormula} | background #ff0000`;
  const countOnlyHandle = "requiredCount | =TRUE | background #ff0000";

  function seedWith(rules: SheetsRule[]): FakeSheetsService {
    return stubSheetsService({
      sheets: [{ ...sheet, conditionalFormats: rules }],
    });
  }

  function rulesLeft(service: FakeSheetsService): SheetsRule[] {
    return service.grid.sheet(itemGid).conditionalFormats ?? [];
  }

  const deleteCount: PendingAlterations = {
    tables: { item: { columns: { requiredCount: { isDeleted: true } } } },
  };
  const insertRef: PendingAlterations = {
    tables: {
      item: {
        newColumns: [{ columns: [{ header: "Ref" }], before: "requiredCount" }],
      },
    },
  };

  it("after a delete, rewrites a whole-Table rule, removes one reading the column and leaves one wholly over it to Sheets", () => {
    const service = seedWith([
      wholeTableRule(columnNames),
      countReadingRule,
      countOnlyRule,
      handDrawnRule,
    ]);

    const { result } = runItem({
      isSending: true,
      alterations: deleteCount,
    });

    const namesAfter = columnNames.filter((name) => name !== "requiredCount");
    expect(rulesLeft(service)).toEqual([
      wholeTableRule(namesAfter),
      handDrawnRule,
    ]);
    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      stops: [],
      didntLand: [],
    });
    expect(result.plan).toEqual([
      {
        subject: { table: "item", column: "requiredCount", path: "isDeleted" },
        what: "delete the column",
        effects: [
          {
            kind: "rulesRemoved",
            handles: [countReadingHandle, countOnlyHandle],
          },
          { kind: "rulesRewritten", table: "item", count: 1, after: "delete" },
        ],
      },
    ]);
  });

  it("after an insert, rewrites a whole-Table rule over the new column too", () => {
    const service = seedWith([wholeTableRule(columnNames), handDrawnRule]);

    const { result } = runItem({ isSending: true, alterations: insertRef });

    const namesAfter = [...columnNames];
    namesAfter.splice(countColIndex, 0, "ref");
    expect(rulesLeft(service)).toEqual([
      wholeTableRule(namesAfter),
      handDrawnRule,
    ]);
    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      stops: [],
      didntLand: [],
    });
    expect(
      result.plan.flatMap(({ effects }) =>
        effects.filter(({ kind }) => kind === "rulesRewritten"),
      ),
    ).toEqual([
      { kind: "rulesRewritten", table: "item", count: 1, after: "insert" },
    ]);
  });

  it("after an append, widens a whole-Table rule over the new column and leaves a column-list rule", () => {
    const service = seedWith([
      wholeTableRule(columnNames),
      countOnlyRule,
      handDrawnRule,
    ]);

    const { result } = runItem({
      isSending: true,
      alterations: {
        tables: { item: { newColumns: [{ columns: [{ header: "Ref" }] }] } },
      },
    });

    expect(rulesLeft(service)).toEqual([
      wholeTableRule([...columnNames, "ref"]),
      countOnlyRule,
      handDrawnRule,
    ]);
    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      stops: [],
      didntLand: [],
    });
    expect(result.checks).toEqual([]);
    expect(
      result.plan.flatMap(({ effects }) =>
        effects.filter(({ kind }) => kind === "rulesRewritten"),
      ),
    ).toEqual([
      { kind: "rulesRewritten", table: "item", count: 1, after: "append" },
    ]);
  });

  it("lists a hand-drawn rule on a dry run, by its handle", () => {
    seedWith([handDrawnRule]);

    const { result } = runItem({ isSending: false, alterations: insertRef });

    expect(result.checks).toEqual([
      expect.objectContaining({
        kind: "handDrawnRule",
        table: "item",
        formula: "=TRUE",
        handle: expect.stringContaining("unmodelable"),
        cause:
          "couldn't be rewritten, and the insert may leave it pointing at the wrong column",
      }),
    ]);
  });

  describe("after a move", () => {
    // On a column no move here cuts or pastes into once the band's insert lands.
    const idFormula = `=\${@id}=""`;

    function wholeTableRuleReading(
      formula: string,
      names: string[],
    ): SheetsRule {
      return formulaRule(
        rangeOver({ colOffset: 0, width: names.length }),
        BraceFormula.compileForRule({
          tableKey: "item",
          formula,
          layout: layoutOf(names),
        }),
      );
    }

    function idReadingRule(names: string[]): SheetsRule {
      return wholeTableRuleReading(idFormula, names);
    }

    // Not the ID column: the fake replays a last column's cut to just before another only under a rule naming neither.
    function noteReadingRule(names: string[]): SheetsRule {
      return wholeTableRuleReading(`=\${@optionalNote}=""`, names);
    }

    function namesMoved(
      names: string[],
      { column, before }: { column: string; before: string },
    ): string[] {
      const moved = names.filter((name) => name !== column);
      moved.splice(moved.indexOf(before), 0, column);
      return moved;
    }

    // Leaves the note column, under the hand-drawn rule, uncut.
    const countBeforeName = {
      column: "requiredCount",
      before: "name",
    } as const;
    const moveAlterations: PendingAlterations = {
      tables: {
        item: {
          moves: [
            {
              columns: [countBeforeName.column],
              before: countBeforeName.before,
            },
          ],
        },
      },
    };

    it("rewrites a whole-Table rule back inside the Table, in the move's batch, on the group's line", () => {
      const service = seedWith([idReadingRule(columnNames), handDrawnRule]);

      const { result } = runItem({
        isSending: true,
        alterations: moveAlterations,
      });

      expect(rulesLeft(service)).toEqual([
        idReadingRule(namesMoved(columnNames, countBeforeName)),
        handDrawnRule,
      ]);
      expect(result).toMatchObject({
        outcome: { kind: "sent" },
        stops: [],
        didntLand: [],
      });
      expect(result.plan).toEqual([
        {
          subject: { table: "item", path: "moves[0]" },
          what: "move requiredCount before name",
          effects: [
            { kind: "rulesRewritten", table: "item", count: 1, after: "move" },
          ],
        },
      ]);
    });

    // The batch leaves it naming the cut column's old letter, so only the rewrite brings it to the column's new place.
    it("rewrites a whole-Table rule reading the moved column to its new place", () => {
      const service = seedWith([
        wholeTableRuleReading(countFormula, columnNames),
        handDrawnRule,
      ]);

      const { result } = runItem({
        isSending: true,
        alterations: moveAlterations,
      });

      expect(rulesLeft(service)).toEqual([
        wholeTableRuleReading(
          countFormula,
          namesMoved(columnNames, countBeforeName),
        ),
        handDrawnRule,
      ]);
      expect(result).toMatchObject({
        outcome: { kind: "sent" },
        stops: [],
        didntLand: [],
      });
    });

    it("rewrites after a move that follows a delete, on the layout both leave", () => {
      const service = seedWith([noteReadingRule(columnNames), handDrawnRule]);
      const nameBeforeId = { column: "name", before: "id" } as const;

      const { result } = runItem({
        isSending: true,
        alterations: {
          tables: {
            item: {
              columns: { requiredCount: { isDeleted: true } },
              moves: [
                {
                  columns: [nameBeforeId.column],
                  before: nameBeforeId.before,
                },
              ],
            },
          },
        },
      });

      const namesLeft = columnNames.filter((name) => name !== "requiredCount");
      expect(rulesLeft(service)).toEqual([
        noteReadingRule(namesMoved(namesLeft, nameBeforeId)),
        handDrawnRule,
      ]);
      expect(result).toMatchObject({ outcome: { kind: "sent" }, stops: [] });
      expect(
        result.plan.flatMap(({ effects }) =>
          effects.filter(({ kind }) => kind === "rulesRewritten"),
        ),
      ).toEqual([
        { kind: "rulesRewritten", table: "item", count: 1, after: "move" },
      ]);
    });

    it("lists a hand-drawn rule on a dry run", () => {
      seedWith([handDrawnRule]);

      const { result } = runItem({
        isSending: false,
        alterations: moveAlterations,
      });

      expect(result.checks).toEqual([
        expect.objectContaining({
          kind: "handDrawnRule",
          table: "item",
          formula: "=TRUE",
          cause:
            "couldn't be rewritten, and the move may leave it pointing at the wrong column",
        }),
      ]);
    });
  });

  it("sends no rule after a header rename", () => {
    const rules = [wholeTableRule(columnNames), handDrawnRule];
    const service = seedWith(rules);

    const { result } = runItem({
      isSending: true,
      alterations: {
        tables: { item: { columns: { optionalNote: { header: "Remark" } } } },
      },
    });

    expect(rulesLeft(service)).toEqual(rules);
    expect(result.checks).toEqual([]);
    expect(result.plan.flatMap(({ effects }) => effects)).toEqual([]);
  });
});

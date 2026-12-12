import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { installedConfigs } from "../01_SpreadsheetSchema/configReaders/configRegister.ts";
import { type PendingAlterations } from "../01_SpreadsheetSchema/configReaders/intendedState.ts";
import {
  layoutGid,
  layoutSheet,
} from "../02_SpreadsheetRaw/spreadsheetRawTestSupport.ts";
import { stubLogger } from "../testSupport/fakeAppsScriptGlobals.ts";
import {
  type FakeSheetsService,
  stubSheetsService,
} from "../testSupport/fakeSheetsService.ts";
import { fakeSpreadsheet } from "../testSupport/fakeSheetsService/fakeSpreadsheet.ts";
import { runLayout } from "./syncCoordinatorTestSupport.ts";

type SheetsRule = GoogleAppsScript.Sheets.Schema.ConditionalFormatRule;

beforeEach(() => {
  stubLogger();
});

afterEach(() => {
  vi.restoreAllMocks();
});

// The previous configs as a send that paired layoutRight with layoutLeft left them.
function recordRightsPairing(): void {
  const { tableConfigs } = installedConfigs();
  // Read before the spy goes on, which would answer the spread.
  const { layoutRight, layoutLeft } = tableConfigs;
  vi.spyOn(tableConfigs, "layoutRight", "get").mockReturnValue({
    ...layoutRight,
    anchorTableId: layoutLeft.tableId,
  } as typeof layoutRight);
}

function rulesLeft(service: FakeSheetsService): SheetsRule[] {
  return service.grid.sheet(layoutGid).conditionalFormats ?? [];
}

// A first send gives the anchor its ID column, which the companion goes without, so the rule's run moves no column: Left is entry, id, amount from column A, Right entry, amount from column E, both headers on row 4.
function seedPairedLayout(): FakeSheetsService {
  recordRightsPairing();
  const service = stubSheetsService({ sheets: [layoutSheet()] });
  runLayout({});
  return service;
}

function addingOn(
  table: "layoutLeft" | "layoutRight",
  formula: string,
): PendingAlterations {
  const add = [
    {
      columns: ["amount"],
      condition: { type: "CUSTOM_FORMULA", values: [formula] },
      format: { backgroundColor: "#ff0000" },
    },
  ];
  return {
    tables: { [table]: { conditionalFormats: { add } } },
  } as PendingAlterations;
}

function redWhen(
  formula: string,
  range: GoogleAppsScript.Sheets.Schema.GridRange,
): SheetsRule {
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

function landedAdd(table: string) {
  return {
    outcome: { kind: "sent" },
    refusals: [],
    didntLand: [],
    landed: expect.arrayContaining([
      expect.objectContaining({
        subject: { table, path: "conditionalFormats.add[0]" },
      }),
    ]),
  };
}

describe("SyncCoordinator.run adds a rule comparing a row with its paired row", () => {
  it("compiles an anchor rule's companion brace to the companion column's address on the rule's top row", () => {
    const service = seedPairedLayout();

    const { result } = runLayout(
      addingOn("layoutLeft", "=${@amount}=${layoutRight[@amount]}"),
    );

    expect(rulesLeft(service)).toEqual([
      redWhen("=$C5=$F5", {
        sheetId: layoutGid,
        startRowIndex: 4,
        endRowIndex: 7,
        startColumnIndex: 2,
        endColumnIndex: 3,
      }),
    ]);
    expect(result).toMatchObject(landedAdd("layoutLeft"));
  });

  it("compiles a companion rule's anchor brace the same way", () => {
    const service = seedPairedLayout();

    const { result } = runLayout(
      addingOn("layoutRight", "=${@amount}<>${layoutLeft[@amount]}"),
    );

    expect(rulesLeft(service)).toEqual([
      redWhen("=$F5<>$C5", {
        sheetId: layoutGid,
        startRowIndex: 4,
        endRowIndex: 6,
        startColumnIndex: 5,
        endColumnIndex: 6,
      }),
    ]);
    expect(result).toMatchObject(landedAdd("layoutRight"));
  });

  it("reads the added rule back with the brace it was added with, so the regen records it as a boolean rule", () => {
    seedPairedLayout();

    const { files } = runLayout(
      addingOn("layoutLeft", "=${@amount}=${layoutRight[@amount]}"),
    );

    expect(files?.conditionalFormatConfigs).toContain(
      `"amount | =\${@amount}=\${layoutRight[@amount]} | background #ff0000": { "kind": "boolean"`,
    );
  });

  it("names the rule by its brace handle among the rules a deletion of its Table removes", () => {
    seedPairedLayout();
    runLayout(addingOn("layoutRight", "=${@amount}<>${layoutLeft[@amount]}"));

    const { result } = runLayout({
      tables: { layoutRight: { isDeleted: true } },
    } as PendingAlterations);

    expect(result.plan).toContainEqual(
      expect.objectContaining({
        subject: { table: "layoutRight", path: "isDeleted" },
        effects: [
          {
            kind: "rulesRemoved",
            handles: [
              "amount | =${@amount}<>${layoutLeft[@amount]} | background #ff0000",
            ],
          },
        ],
      }),
    );
  });

  it("refuses before any read a brace naming a Table not paired with the rule's, writing no rule", () => {
    const service = stubSheetsService({ sheets: [layoutSheet()] });

    const { result } = runLayout(
      addingOn("layoutLeft", "=${@amount}=${layoutRight[@amount]}"),
    );

    expect(rulesLeft(service)).toEqual([]);
    expect(result.refusals).toEqual([
      {
        kind: "unpairedRuleBrace",
        table: "layoutLeft",
        path: "conditionalFormats.add[0].condition.values[0]",
        brace: "${layoutRight[@amount]}",
        braceTable: "layoutRight",
      },
    ]);
  });

  it("still refuses a paired Table's whole-column brace, writing no rule", () => {
    const service = seedPairedLayout();

    expect(() =>
      runLayout(
        addingOn("layoutLeft", "=COUNTIF(${layoutRight[amount]}, ${@amount})"),
      ),
    ).toThrow("names another Table's whole column");
    expect(rulesLeft(service)).toEqual([]);
  });
});

describe("SyncCoordinator.run rewrites an anchor's rules after a column change on the anchor", () => {
  const companionFormula = "=${@entry}=${layoutRight[@amount]}";
  const ownFormula = "=${@entry}=0";
  // Over column A, left of each change, so the change leaves the rule where it was.
  const entryRange = {
    sheetId: layoutGid,
    startRowIndex: 4,
    endRowIndex: 7,
    startColumnIndex: 0,
    endColumnIndex: 1,
  };

  // Left is entry, id, amount from column A and Right entry, amount from column E, so a change on Left shifts Right.
  function seedWithAnchorRules(): FakeSheetsService {
    const service = seedPairedLayout();
    const add = [companionFormula, ownFormula].map((formula) => ({
      columns: ["entry"],
      condition: { type: "CUSTOM_FORMULA", values: [formula] },
      format: { backgroundColor: "#ff0000" },
    }));
    runLayout({
      tables: { layoutLeft: { conditionalFormats: { add } } },
    } as PendingAlterations);
    return service;
  }

  function expectEntryRules(
    service: FakeSheetsService,
    companionAmount: string,
  ): void {
    const rules = rulesLeft(service);
    expect(rules).toHaveLength(2);
    expect(rules).toEqual(
      expect.arrayContaining([
        redWhen(`=$A5=${companionAmount}`, entryRange),
        redWhen("=$A5=0", entryRange),
      ]),
    );
  }

  function expectReadBack(conditionalFormatConfigs: string | undefined): void {
    for (const formula of [companionFormula, ownFormula]) {
      expect(conditionalFormatConfigs).toContain(
        `"entry | ${formula} | background #ff0000": { "kind": "boolean"`,
      );
    }
  }

  it("keeps a companion brace on the companion's column after a delete shifts the companion left", () => {
    const service = seedWithAnchorRules();

    const { result, files } = runLayout({
      tables: { layoutLeft: { columns: { amount: { isDeleted: true } } } },
    } as PendingAlterations);

    expect(result).toMatchObject({ outcome: { kind: "sent" }, didntLand: [] });
    expectEntryRules(service, "$E5");
    expectReadBack(files?.conditionalFormatConfigs);
  });

  it("keeps a companion brace on the companion's column after an insert shifts the companion right", () => {
    const service = seedWithAnchorRules();

    const { result, files } = runLayout({
      tables: {
        layoutLeft: {
          newColumns: [{ columns: [{ header: "Note" }], before: "amount" }],
        },
      },
    } as PendingAlterations);

    expect(result).toMatchObject({ outcome: { kind: "sent" }, didntLand: [] });
    expectEntryRules(service, "$G5");
    expectReadBack(files?.conditionalFormatConfigs);
  });
});

describe("SyncCoordinator.run reads a hand-drawn rule holding its paired Table's address", () => {
  const rightAmountRule = redWhen("=$F5<>$C5", {
    sheetId: layoutGid,
    startRowIndex: 4,
    endRowIndex: 6,
    startColumnIndex: 5,
    endColumnIndex: 6,
  });

  // Drawn after each of the first send's batches, so it lands on the layout that send leaves, which the regen then reads.
  function regenWithDrawnRule(): string | undefined {
    stubSheetsService({
      sheets: [layoutSheet()],
      afterEachBatchUpdate: (spreadsheet) => {
        fakeSpreadsheet.sheet(spreadsheet, layoutGid).conditionalFormats = [
          rightAmountRule,
        ];
      },
    });
    return runLayout({}).files?.conditionalFormatConfigs;
  }

  it("records a companion rule's anchor address on the top row as the anchor's same-row brace", () => {
    recordRightsPairing();

    expect(regenWithDrawnRule()).toContain(
      `"layoutRight": {\n      "amount | =\${@amount}<>\${layoutLeft[@amount]} | background #ff0000": { "kind": "boolean"`,
    );
  });

  it("keeps the rule unmodelable when the two Tables aren't paired", () => {
    expect(regenWithDrawnRule()).toContain(`"F5:F6 | unmodelable`);
  });
});

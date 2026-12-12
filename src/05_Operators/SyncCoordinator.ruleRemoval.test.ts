import { Val } from "@byronbroughten/utils/val";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { type PendingAlterations } from "../01_SpreadsheetSchema/configReaders/intendedState.ts";
import { stubLogger } from "../testSupport/fakeAppsScriptGlobals.ts";
import {
  type FakeSheetsService,
  stubSheetsService,
} from "../testSupport/fakeSheetsService.ts";
import { fakeSpreadsheet } from "../testSupport/fakeSheetsService/fakeSpreadsheet.ts";
import {
  itemColumns,
  itemGid,
  itemSheet,
  runItem,
} from "./syncCoordinatorTestSupport.ts";

type SheetsRule = GoogleAppsScript.Sheets.Schema.ConditionalFormatRule;

beforeEach(() => {
  stubLogger();
});

afterEach(() => {
  vi.restoreAllMocks();
});

describe("SyncCoordinator.run conditional-format rule removal", () => {
  const itemTable = Val.assert(itemSheet().tables?.[0], "the Item Table");
  const firstColIndex = Val.assert(itemTable.startColumnIndex, "first col");
  const headerRowIndex = Val.assert(itemTable.startRowIndex, "header row");
  const endRowIndex = Val.assert(itemTable.endRowIndex, "end row");
  const [firstColumn, secondColumn] = Object.keys(itemColumns);

  function bodyRange(
    colOffset: number,
  ): GoogleAppsScript.Sheets.Schema.GridRange {
    return {
      sheetId: itemGid,
      startRowIndex: headerRowIndex + 1,
      endRowIndex,
      startColumnIndex: firstColIndex + colOffset,
      endColumnIndex: firstColIndex + colOffset + 1,
    };
  }

  function trueRule(colOffset: number): SheetsRule {
    return {
      ranges: [bodyRange(colOffset)],
      booleanRule: {
        condition: {
          type: "CUSTOM_FORMULA",
          values: [{ userEnteredValue: "=TRUE" }],
        },
        format: { backgroundColor: { red: 1, green: 0, blue: 0 } },
      },
    };
  }

  // A gradient has no brace form, so the configs record it as unmodelable.
  const gradientRule: SheetsRule = {
    ranges: [bodyRange(0)],
    gradientRule: {
      minpoint: { type: "MIN", color: { red: 1, green: 1, blue: 1 } },
      maxpoint: { type: "MAX", color: { red: 0, green: 1, blue: 0 } },
    },
  };

  const firstHandle = `${firstColumn} | =TRUE | background #ff0000`;
  const secondHandle = `${secondColumn} | =TRUE | background #ff0000`;
  const gradientHandle = `A5:A5 | unmodelable ${JSON.stringify({
    gradientRule: gradientRule.gradientRule,
  })}`;

  function seedWithRules(): FakeSheetsService {
    return stubSheetsService({
      sheets: [
        {
          ...itemSheet(),
          conditionalFormats: [trueRule(0), gradientRule, trueRule(1)],
        },
      ],
    });
  }

  function removing(handles: string[]): PendingAlterations {
    return { tables: { item: { conditionalFormats: { remove: handles } } } };
  }

  function rulesLeft(service: FakeSheetsService): SheetsRule[] {
    return service.grid.sheet(itemGid).conditionalFormats ?? [];
  }

  it("removes the rule a handle names, leaving the Table's others", () => {
    const service = seedWithRules();

    const { result, files } = runItem({
      isSending: true,
      alterations: removing([firstHandle]),
    });

    expect(rulesLeft(service)).toEqual([gradientRule, trueRule(1)]);
    expect(result).toMatchObject({
      outcome: { kind: "sent" },
      refusals: [],
      stops: [],
      didntLand: [],
    });
    const emitted = Val.assert(files, "emitted files");
    expect(emitted.conditionalFormatConfigs).not.toContain(firstHandle);
    expect(emitted.conditionalFormatConfigs).toContain(secondHandle);
    expect(emitted.alterations).toContain("makePendingAlterations({})");
  });

  it("removes an unmodelable rule by its handle, each delete indexed after the ones sent before it", () => {
    const service = seedWithRules();

    const { result } = runItem({
      isSending: true,
      alterations: removing([firstHandle, gradientHandle]),
    });

    expect(rulesLeft(service)).toEqual([trueRule(1)]);
    expect(result).toMatchObject({ outcome: { kind: "sent" }, stops: [] });
  });

  it("removes one of two equal rules, landing though the other takes its handle", () => {
    const service = stubSheetsService({
      sheets: [
        {
          ...itemSheet(),
          conditionalFormats: [trueRule(0), trueRule(0), trueRule(1)],
        },
      ],
    });

    const { result, files } = runItem({
      isSending: true,
      alterations: removing([firstHandle, firstHandle]),
    });

    expect(rulesLeft(service)).toEqual([trueRule(0), trueRule(1)]);
    expect(result).toMatchObject({ outcome: { kind: "sent" }, didntLand: [] });
    expect(files?.alterations).toContain("makePendingAlterations({})");
  });

  it("stops before any send on a handle no rule has now, listing the Table's handles and still refreshing the configs", () => {
    const service = seedWithRules();
    const changedHandle = `${firstColumn} | =FALSE | background #ff0000`;

    const { result, files } = runItem({
      isSending: true,
      alterations: removing([changedHandle]),
    });

    expect(service.batchUpdateCount()).toBe(0);
    expect(rulesLeft(service)).toHaveLength(3);
    expect(result).toMatchObject({
      outcome: { kind: "stopped" },
      refusals: [],
      stops: [
        {
          kind: "noSuchRule",
          table: "item",
          path: `conditionalFormats.remove["${changedHandle}"]`,
          handles: [firstHandle, gradientHandle, secondHandle],
        },
      ],
    });
    expect(files?.conditionalFormatConfigs).toContain(secondHandle);
  });

  describe("beside an add under the same handle", () => {
    const firstTrueAdd = {
      columns: [Val.assert(firstColumn, "first column")],
      condition: { type: "CUSTOM_FORMULA" as const, values: ["=TRUE"] },
      format: { backgroundColor: "#ff0000" },
    };
    const removingAndAdding: PendingAlterations = {
      tables: {
        item: {
          conditionalFormats: { remove: [firstHandle], add: [firstTrueAdd] },
        },
      },
    };
    const seeded = {
      ...itemSheet(),
      conditionalFormats: [trueRule(0), trueRule(1)],
    };

    it("lands the removal once the old rule is gone, leaving neither entry pending", () => {
      const service = stubSheetsService({ sheets: [seeded] });

      const { result, files } = runItem({
        isSending: true,
        alterations: removingAndAdding,
      });

      expect(rulesLeft(service)).toEqual([trueRule(0), trueRule(1)]);
      expect(result).toMatchObject({
        outcome: { kind: "sent" },
        didntLand: [],
      });
      expect(files?.alterations).toContain("makePendingAlterations({})");
    });

    it("plans no removal of the added rule on the next sync", () => {
      const service = stubSheetsService({ sheets: [seeded] });
      const first = runItem({
        isSending: true,
        alterations: removingAndAdding,
      });
      // The pending alterations the first run left are the next sync's.
      expect(first.files?.alterations).toContain("makePendingAlterations({})");

      const { result } = runItem({ isSending: true, alterations: {} });

      expect(rulesLeft(service)).toEqual([trueRule(0), trueRule(1)]);
      expect(result).toMatchObject({ plan: [] });
    });

    it("keeps a removal whose old rule the refetch still shows beside the added one", () => {
      // Puts the old rule back once its removal's batch takes it, so only the add lands.
      const service = stubSheetsService({
        sheets: [seeded],
        afterEachBatchUpdate(spreadsheet) {
          const sheet = fakeSpreadsheet.sheet(spreadsheet, itemGid);
          const rules = sheet.conditionalFormats ?? [];
          const hasOldRule = rules.some(
            (rule) => JSON.stringify(rule) === JSON.stringify(trueRule(0)),
          );
          if (!hasOldRule) sheet.conditionalFormats = [trueRule(0), ...rules];
        },
      });

      const { result, files } = runItem({
        isSending: true,
        alterations: removingAndAdding,
      });

      expect(rulesLeft(service)).toEqual([
        trueRule(0),
        trueRule(0),
        trueRule(1),
      ]);
      expect(result).toMatchObject({
        outcome: { kind: "sent" },
        didntLand: [
          {
            subject: {
              table: "item",
              path: `conditionalFormats.remove["${firstHandle}"]`,
            },
          },
        ],
      });
      expect(files?.alterations).toContain(firstHandle);
      expect(files?.alterations).not.toContain("add:");
    });
  });
});

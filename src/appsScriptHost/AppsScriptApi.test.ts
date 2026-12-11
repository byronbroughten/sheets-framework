import { beforeEach, describe, expect, it, vi } from "vitest";

import { getColumnTraitByName } from "../01_SpreadsheetSchema/configReaders/columnConfigsTypes.ts";
import { installedConfigs } from "../01_SpreadsheetSchema/configReaders/configRegister.ts";
import { getTableTraitByName } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { expectedSheetLayout } from "../testSupport/expectedSheetLayout.ts";
import {
  stubLogger,
  stubScriptAndSpreadsheetApp,
} from "../testSupport/fakeAppsScriptGlobals.ts";
import {
  buildGridRows,
  stubSheetsService,
} from "../testSupport/fakeSheetsService.ts";
import { AppsScriptApi } from "./AppsScriptApi.ts";

const runItemGid = getTableTraitByName("runItem", "sheetGid");
const resultColIndex = 1;
const configs = installedConfigs();

// Google's event rows and columns are 1-based.
function onEditEvent({
  sheetGid,
  rowIndexBase0,
  colIndexBase0,
  value,
}: {
  sheetGid: number;
  rowIndexBase0: number;
  colIndexBase0: number;
  value: string;
}): GoogleAppsScript.Events.SheetsOnEdit {
  return {
    range: {
      getSheet: () => ({ getSheetId: () => sheetGid }),
      getRow: () => rowIndexBase0 + 1,
      getColumn: () => colIndexBase0 + 1,
    },
    value,
  } as unknown as GoogleAppsScript.Events.SheetsOnEdit;
}

beforeEach(() => {
  stubLogger();
});

describe("AppsScriptApi.handleSheetEdit", () => {
  it("decodes the event and dispatches an action-row tick through the run", () => {
    stubSheetsService({
      sheets: [
        {
          sheetId: runItemGid,
          title: "Run item",
          rows: buildGridRows({
            0: [
              getColumnTraitByName({
                tableName: "runItem",
                columnName: "id",
                key: "columnId",
              }),
              getColumnTraitByName({
                tableName: "runItem",
                columnName: "result",
                key: "columnId",
              }),
            ],
            3: ["ID", "Result"],
            4: ["r:rit:row4", ""],
          }),
          table: { endRowIndex: 5 },
        },
      ],
    });
    const calls: string[] = [];
    AppsScriptApi.handleSheetEdit(
      {
        configs,
        endpoints: {
          runItem_result: {
            action: () => {
              calls.push("result");
            },
          },
        },
      },
      onEditEvent({
        sheetGid: runItemGid,
        rowIndexBase0: expectedSheetLayout.actionRowIndex,
        colIndexBase0: resultColIndex,
        value: "TRUE",
      }),
    );
    expect(calls).toEqual(["result"]);
  });

  it("decodes a data-row tick as no match, costing no fetch", () => {
    const { getByDataFilterCalls } = stubSheetsService({
      sheets: [
        {
          sheetId: runItemGid,
          title: "Run item",
          rows: buildGridRows({
            3: ["ID", "Result"],
            4: ["r:rit:row4", true],
          }),
          table: { endRowIndex: 5 },
        },
      ],
    });
    const calls: string[] = [];
    AppsScriptApi.handleSheetEdit(
      {
        configs,
        endpoints: {
          runItem_result: {
            action: () => {
              calls.push("result");
            },
          },
        },
      },
      onEditEvent({
        sheetGid: runItemGid,
        rowIndexBase0: expectedSheetLayout.topDataRowIndex,
        colIndexBase0: resultColIndex,
        value: "TRUE",
      }),
    );
    expect(calls).toEqual([]);
    expect(getByDataFilterCalls).toHaveLength(0);
  });
});

describe("AppsScriptApi.handleSheetEdit, with no source installed", () => {
  it("reaches for the Google Sheets source on an action-row tick", async () => {
    vi.resetModules();
    const fresh = await import("./AppsScriptApi.ts");
    stubScriptAndSpreadsheetApp({ spreadsheetId: null });
    expect(() =>
      fresh.AppsScriptApi.handleSheetEdit(
        { configs, endpoints: {} },
        onEditEvent({
          sheetGid: runItemGid,
          rowIndexBase0: expectedSheetLayout.actionRowIndex,
          colIndexBase0: resultColIndex,
          value: "TRUE",
        }),
      ),
    ).toThrow("bind the Apps Script project to its spreadsheet");
  });
});

import { Val } from "@byronbroughten/utils/val";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { installedConfigs } from "../01_SpreadsheetSchema/configReaders/configRegister.ts";
import { type IdNameMapGeneric } from "../01_SpreadsheetSchema/configReaders/idNameMapTypes.ts";
import { type PendingAlterations } from "../01_SpreadsheetSchema/configReaders/intendedState.ts";
import { type WideAlterations } from "../01_SpreadsheetSchema/configReaders/SyncPlanner/wideAlterations.ts";
import { getTableTraitByName } from "../01_SpreadsheetSchema/configReaders/tableConfigsTypes.ts";
import { stubLogger } from "../testSupport/fakeAppsScriptGlobals.ts";
import {
  type FakeSheetsService,
  stubSheetsService,
} from "../testSupport/fakeSheetsService.ts";
import { fakeTableSheet } from "../testSupport/fakeSheetsService/fakeTableSheet.ts";
import {
  type ConfigRegeneration,
  SyncCoordinator,
  type SyncRun,
} from "./SyncCoordinator.ts";
import {
  columnConfigs,
  columnsByHeader,
  frame,
  itemColumns,
  itemGid,
  itemRowId,
  itemSheet,
  logSheet,
  noteColIndex,
  previousItemAndLogMap,
  previousItemMap,
  seedFixture,
  withTablesOf,
} from "./syncCoordinatorTestSupport.ts";

beforeEach(() => {
  stubLogger();
});

afterEach(() => {
  vi.restoreAllMocks();
});

const itemTableName = getTableTraitByName("item", "tableName");
const logGid = getTableTraitByName("log", "sheetGid");
const logEntryColIndex = Object.keys(columnConfigs.log).indexOf("entry");

function bodyCellsOf(
  service: FakeSheetsService,
  { sheetGid, colIndex }: { sheetGid: number; colIndex: number },
): unknown[] {
  return service.grid
    .sheet(sheetGid)
    .bodyRows()
    .map((row) => row[colIndex]);
}

// The emitted line of one column, found inside its Table's block, since column names repeat across Tables.
function emittedColumn(
  files: ConfigRegeneration,
  { tableKey, columnName }: { tableKey: string; columnName: string },
): string {
  const lines = files.columnConfigs.split("\n");
  const tableLine = lines.indexOf(`  "${tableKey}": {`);
  const line = lines
    .slice(tableLine + 1)
    .find((sourceLine) => sourceLine.startsWith(`    "${columnName}": `));
  return Val.assert(line, `emitted ${tableKey}.${columnName} column`);
}

describe("SyncCoordinator.run sends a same-row brace between an anchor Table and its companion", () => {
  // The previous configs as a send that paired Log, which has no ID column, with Item left them.
  beforeEach(() => {
    const { tableConfigs } = installedConfigs();
    // Read before the spy goes on, which would answer the spread.
    const { log } = tableConfigs;
    vi.spyOn(tableConfigs, "log", "get").mockReturnValue({
      ...log,
      anchorTableId: getTableTraitByName("item", "tableId"),
    } as typeof log);
  });

  // Item carries the name the previous configs record, which a compiled reference uses.
  function seedPair(): FakeSheetsService {
    return seedFixture({
      item: { name: itemTableName },
      extraSheets: [logSheet("=1")],
    });
  }

  function sendPair(alterations: PendingAlterations): SyncRun {
    return SyncCoordinator.init().run({
      isSending: true,
      intendedState: { alterations },
      previousIdNameMap: previousItemAndLogMap(),
      forcedTraits: [],
      frame,
    });
  }

  it("fills the companion's column with a SINGLE reference to the anchor's ID column, and the configs record the brace", () => {
    const service = seedPair();

    const { result, files } = sendPair({
      tables: { log: { columns: { entry: { formula: "=${item[@id]}" } } } },
    });

    expect(result).toMatchObject({ outcome: { kind: "sent" }, refusals: [] });
    expect(
      bodyCellsOf(service, { sheetGid: logGid, colIndex: logEntryColIndex }),
    ).toEqual([
      {
        isFormula: true,
        value: `=SINGLE(${itemTableName}[${itemColumns.id.header}])`,
      },
    ]);
    expect(
      emittedColumn(Val.assert(files, "emitted files"), {
        tableKey: "log",
        columnName: "entry",
      }),
    ).toContain('"formula": "=${item[@id]}"');
  });

  it("fills the anchor's column with a SINGLE reference to a companion column, and the configs record the brace", () => {
    const service = seedPair();

    const { result, files } = sendPair({
      tables: {
        item: { columns: { optionalNote: { formula: "=${log[@entry]}" } } },
      },
    });

    expect(result).toMatchObject({ outcome: { kind: "sent" }, refusals: [] });
    const logTableName = getTableTraitByName("log", "tableName");
    const entryHeader = columnConfigs.log.entry.header;
    expect(
      bodyCellsOf(service, { sheetGid: itemGid, colIndex: noteColIndex }),
    ).toEqual([
      { isFormula: true, value: `=SINGLE(${logTableName}[${entryHeader}])` },
    ]);
    expect(
      emittedColumn(Val.assert(files, "emitted files"), {
        tableKey: "item",
        columnName: "optionalNote",
      }),
    ).toContain('"formula": "=${log[@entry]}"');
  });
});

describe("SyncCoordinator.run grants a companion API access with its pairing", () => {
  const notesTableId = "notes";
  // A Sheets Table name holds no space, so a formula can name it bare.
  const notesTableName = "Desk_Notes";
  const anchorFormula = `=SINGLE(${notesTableName}[Note])`;

  // Item's note column already reads Desk Notes on its own sheet row; Desk Notes sits right of Item, sharing no cell.
  function seedItemReadingNotes(): FakeSheetsService {
    const notes = fakeTableSheet.build({
      sheetId: itemGid,
      title: "Item",
      tableId: notesTableId,
      name: notesTableName,
      columnConfigs: columnsByHeader({ headers: ["Note", "Owner"] }),
      columnNames: ["Note", "Owner"],
      bodyRows: [{ Note: "Call back" }],
      startColumnIndex: Object.keys(itemColumns).length + 2,
    });
    const item = itemSheet({
      name: itemTableName,
      bodyRows: [
        {
          id: itemRowId,
          optionalNote: {
            value: "Call back",
            isFormula: true,
            formula: anchorFormula,
          },
        },
      ],
    });
    return stubSheetsService({
      sheets: [withTablesOf({ tab: item, other: notes })],
    });
  }

  function previousMapWithNotes(): IdNameMapGeneric {
    const map = previousItemMap();
    map.tables[notesTableId] = { name: "deskNotes", sheetGid: itemGid };
    const itemTab = Val.assert(map.tabs[String(itemGid)], "the item tab");
    itemTab.tableIds = [...itemTab.tableIds, notesTableId];
    return map;
  }

  it("regenerates the anchor's SINGLE reference to the companion's column in brace form", () => {
    seedItemReadingNotes();
    // Wide, since the dev map's types don't hold Desk Notes.
    const grantAndPair: WideAlterations = {
      tables: { deskNotes: { hasApiAccess: true, anchorTable: "item" } },
    };

    const { result, files } = SyncCoordinator.init().run({
      isSending: true,
      intendedState: { alterations: grantAndPair as PendingAlterations },
      previousIdNameMap: previousMapWithNotes(),
      forcedTraits: [],
      frame,
    });

    expect(result).toMatchObject({ outcome: { kind: "sent" }, refusals: [] });
    expect(
      emittedColumn(Val.assert(files, "emitted files"), {
        tableKey: "item",
        columnName: "optionalNote",
      }),
    ).toContain('"formula": "=${deskNotes[@note]}"');
  });
});

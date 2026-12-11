import { describe, expect, it } from "vitest";

import { tableLayout } from "../01_SpreadsheetSchema/tableLayout.ts";
import { fakeSheetsHttpTransport } from "../testSupport/fakeSheetsHttpTransport.ts";
import {
  type FakeCell,
  type FakeSheetsService,
  stubSheetsService,
} from "../testSupport/fakeSheetsService.ts";
import {
  SendSnapshotRestorer,
  type SnapshotRestore,
} from "./SendSnapshotRestorer.ts";
import type { SendSnapshot, SnapshotColumn } from "./SendSnapshotTaker.ts";

const sheetGid = 7;
const leftTableId = `fake-table-${sheetGid}`;
const rightTableId = `fake-table-${sheetGid}-1`;
const headerRowIndex = tableLayout.headRowOffsets.columnId;
const topDataRowIndex = tableLayout.headerZoneDepth;

// A column of one of the two Tables: its column ID, header and one data value.
interface SideColumn {
  columnId: string;
  header: string;
  value: string;
}

function sideColumn(name: string): SideColumn {
  return { columnId: `c:${name}`, header: name, value: `${name} value` };
}

// The two columns on the Tables' shared edge.
const leftLast = sideColumn("L2");
const rightFirst = sideColumn("R0");
const leftColumns = [sideColumn("L0"), sideColumn("L1"), leftLast];
const rightColumns = [
  rightFirst,
  sideColumn("R1"),
  sideColumn("R2"),
  sideColumn("R3"),
];

function headRow(columns: SideColumn[], key: keyof SideColumn): FakeCell[] {
  return columns.map((column) => column[key]);
}

// Two Tables on one header row, the left one's columns then the right one's, with the deleted column gone from its Table.
function stubSideBySide(deleted: SideColumn): FakeSheetsService {
  const left = leftColumns.filter((column) => column !== deleted);
  const right = rightColumns.filter((column) => column !== deleted);
  const columns = [...left, ...right];
  const endRowIndex = topDataRowIndex + 1;
  return stubSheetsService({
    sheets: [
      {
        sheetId: sheetGid,
        title: "Side By Side",
        rows: [
          headRow(columns, "columnId"),
          [],
          [],
          headRow(columns, "header"),
          headRow(columns, "value"),
        ],
        tables: [
          {
            startRowIndex: headerRowIndex,
            startColumnIndex: 0,
            endRowIndex,
            endColumnIndex: left.length,
          },
          {
            startRowIndex: headerRowIndex,
            startColumnIndex: left.length,
            endRowIndex,
            endColumnIndex: columns.length,
          },
        ],
      },
    ],
  });
}

function savedColumn({
  column,
  colIndex,
  tableId,
}: {
  column: SideColumn;
  colIndex: number;
  tableId: string;
}): SnapshotColumn {
  return {
    sheetGid,
    tabTitle: "Side By Side",
    table: column.header.startsWith("L") ? "Left" : "Right",
    tableId,
    header: column.header,
    colIndex,
    columnIdRowIndex: 0,
    columnId: column.columnId,
    headValues: [column.columnId, "", "", column.header],
    cellsByRowId: {},
    writtenByRowId: {},
    cellsWithoutRowId: [{ sheetRow: topDataRowIndex + 1, value: column.value }],
  };
}

function restoreOver(
  fake: FakeSheetsService,
  snapshot: SendSnapshot,
): SnapshotRestore {
  const restore = SendSnapshotRestorer.init({
    spreadsheetId: "spreadsheet-under-test",
    transport: fakeSheetsHttpTransport(fake),
    snapshot,
  }).restore({
    shouldLeaveChanged: false,
    fileTraits: { restorable: [], changed: [] },
  });
  if (restore.kind !== "restored") {
    throw new Error(`The restore was refused: ${JSON.stringify(restore)}`);
  }
  return restore;
}

function restoreColumnOver(
  fake: FakeSheetsService,
  column: SnapshotColumn,
): SnapshotRestore {
  return restoreOver(fake, {
    columns: [column],
    traits: [],
    versionHistoryItems: [],
  });
}

function tableSpans(fake: FakeSheetsService): [string, number, number][] {
  return fake.grid
    .sheet(sheetGid)
    .tables.map(({ tableId, range }) => [
      tableId ?? "",
      range?.startColumnIndex ?? 0,
      range?.endColumnIndex ?? 0,
    ]);
}

const allColumns = [...leftColumns, ...rightColumns];

// Both Tables at their pre-send spans, every column's head rows back in place, the recreated column's data row blank.
function expectBothTablesWhole(
  fake: FakeSheetsService,
  recreated: SideColumn,
): void {
  expect(tableSpans(fake)).toEqual([
    [leftTableId, 0, leftColumns.length],
    [rightTableId, leftColumns.length, allColumns.length],
  ]);
  const values = fake.grid.sheet(sheetGid).values();
  expect(values[0]).toEqual(headRow(allColumns, "columnId"));
  expect(values[headerRowIndex]).toEqual(headRow(allColumns, "header"));
  expect(values[topDataRowIndex]).toEqual(
    allColumns.map((column) => (column === recreated ? null : column.value)),
  );
}

// The fixture's Tables have no ID column, so a saved value has no row to land on.
function expectNamedBySheetRow(
  restore: SnapshotRestore,
  column: SideColumn,
): void {
  expect(restore.homelessRows).toEqual([
    {
      tabTitle: "Side By Side",
      header: column.header,
      row: `row ${topDataRowIndex + 1}`,
    },
  ]);
}

describe("restore of a column deleted on the shared edge of two side-by-side Tables", () => {
  it("recreates the right Table's first column inside the right Table, naming its saved value by sheet row", () => {
    const fake = stubSideBySide(rightFirst);

    const restore = restoreColumnOver(
      fake,
      savedColumn({
        column: rightFirst,
        colIndex: leftColumns.length,
        tableId: rightTableId,
      }),
    );

    expectBothTablesWhole(fake, rightFirst);
    expectNamedBySheetRow(restore, rightFirst);
  });

  it("recreates the left Table's last column inside the left Table, naming its saved value by sheet row", () => {
    const fake = stubSideBySide(leftLast);

    const restore = restoreColumnOver(
      fake,
      savedColumn({
        column: leftLast,
        colIndex: leftColumns.length - 1,
        tableId: leftTableId,
      }),
    );

    expectBothTablesWhole(fake, leftLast);
    expectNamedBySheetRow(restore, leftLast);
  });

  it("lists a column whose Table's ID is gone as not restored, recreating nothing", () => {
    const fake = stubSideBySide(rightFirst);
    const before = fake.grid.sheet(sheetGid).values();
    const column = savedColumn({
      column: rightFirst,
      colIndex: leftColumns.length,
      tableId: "fake-table-gone",
    });

    const restore = restoreColumnOver(fake, column);

    expect(restore.goneColumns).toEqual([column]);
    expect(fake.grid.sheet(sheetGid).values()).toEqual(before);
  });
});

// Two Tables on one header row, each an ID column then a value column, with two data rows.
const headRows: FakeCell[][] = [
  ["c:lid", "c:lval", "c:rid", "c:rval"],
  [],
  [],
  ["Left ID", "Left value", "Right ID", "Right value"],
];

function stubSideBySideWithIds(dataRows: FakeCell[][]): FakeSheetsService {
  const endRowIndex = topDataRowIndex + dataRows.length;
  return stubSheetsService({
    sheets: [
      {
        sheetId: sheetGid,
        title: "Side By Side",
        rows: [...headRows, ...dataRows],
        tables: [
          {
            startRowIndex: headerRowIndex,
            startColumnIndex: 0,
            endRowIndex,
            endColumnIndex: 2,
          },
          {
            startRowIndex: headerRowIndex,
            startColumnIndex: 2,
            endRowIndex,
            endColumnIndex: 4,
          },
        ],
      },
    ],
  });
}

// A column as the send saved it, each value by its row's ID; the send overwrote each value column's cells and none of an ID column's.
function savedIdTableColumn(
  colIndex: number,
  cellsByRowId: Record<string, string>,
): SnapshotColumn {
  const isLeft = colIndex < 2;
  const isIdColumn = colIndex % 2 === 0;
  const writtenByRowId = Object.fromEntries(
    Object.keys(cellsByRowId).map((rowId) => [rowId, "overwritten"]),
  );
  return {
    sheetGid,
    tabTitle: "Side By Side",
    table: isLeft ? "Left" : "Right",
    tableId: isLeft ? leftTableId : rightTableId,
    header: String(headRows[headerRowIndex]?.[colIndex] ?? ""),
    colIndex,
    columnIdRowIndex: 0,
    columnId: String(headRows[0]?.[colIndex] ?? ""),
    idColumnId: isLeft ? "c:lid" : "c:rid",
    headValues: headRows.map((row) => String(row[colIndex] ?? "")),
    cellsByRowId,
    writtenByRowId: isIdColumn ? {} : writtenByRowId,
    cellsWithoutRowId: [],
  };
}

describe("restore of two side-by-side Tables with ID columns", () => {
  it("puts each Table's saved values on the rows holding its own row IDs", () => {
    // The left Table's rows swapped since the send, the right Table's not; both value columns overwritten.
    const fake = stubSideBySideWithIds([
      ["l:2", "overwritten", "r:1", "overwritten"],
      ["l:1", "overwritten", "r:2", "overwritten"],
    ]);

    restoreOver(fake, {
      columns: [
        savedIdTableColumn(0, { "l:1": "l:1", "l:2": "l:2" }),
        savedIdTableColumn(1, { "l:1": "Left one", "l:2": "Left two" }),
        savedIdTableColumn(2, { "r:1": "r:1", "r:2": "r:2" }),
        savedIdTableColumn(3, { "r:1": "Right one", "r:2": "Right two" }),
      ],
      traits: [],
      versionHistoryItems: [],
    });

    expect(fake.grid.sheet(sheetGid).values().slice(topDataRowIndex)).toEqual([
      ["l:2", "Left two", "r:1", "Right one"],
      ["l:1", "Left one", "r:2", "Right two"],
    ]);
  });
});

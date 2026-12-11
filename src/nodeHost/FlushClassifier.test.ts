import { describe, expect, it } from "vitest";

import type {
  GoogleRequest,
  ModeledRequestVerb,
} from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import { assertType, type IsExactly } from "../testSupport/typeAssertions.ts";
import {
  FlushClassifier,
  type FlushClassifierProps,
} from "./FlushClassifier.ts";
import type {
  FlushRead,
  HeldItem,
} from "./FlushClassifier/flushClassifierTypes.ts";
import { judgedReadsOf } from "./FlushClassifier/judgedReads.ts";
import type { requestJudgements } from "./FlushClassifier/requestJudgements.ts";

type GoogleCellData = GoogleAppsScript.Sheets.Schema.CellData;

const gid = 7;

// The Payments Table: header on sheet row 5 (index 4), body rows at indexes 5 to 7, columns A to D.
const payments = {
  headerRow: 4,
  bodyRows: [5, 6, 7],
  endRow: 8,
  cols: { name: 0, id: 1, amount: 2, total: 3 },
  endCol: 4,
} as const;

function text(stringValue: string): GoogleCellData {
  return { effectiveValue: { stringValue }, userEnteredValue: {} };
}

function number(numberValue: number): GoogleCellData {
  return { effectiveValue: { numberValue }, userEnteredValue: {} };
}

function formula(formulaValue: string, numberValue: number): GoogleCellData {
  return {
    effectiveValue: { numberValue },
    userEnteredValue: { formulaValue },
  };
}

const empty: GoogleCellData = {};

// Head rows above the header (indexes 0 to 3), then the header, then three body rows; row 7 is wholly empty, so Google trims it.
const paymentsRows: GoogleCellData[][] = [
  [
    text("c:pay:name"),
    text("c:pay:id"),
    text("c:pay:amount"),
    text("c:pay:total"),
  ],
  [empty, empty, empty, empty],
  [empty, empty, empty, empty],
  [empty, empty, empty, empty],
  [text("Name"), text("ID"), text("Amount"), text("Total")],
  [text("Rent"), text("pay-0001"), number(1200), formula("=C6*2", 2400)],
  [text("Deposit"), empty, empty, formula("=C7*2", 0)],
];

function paymentsRead({
  rows = paymentsRows,
  amountType = "DOUBLE",
}: { rows?: GoogleCellData[][]; amountType?: string } = {}): FlushRead {
  return {
    gridRanges: [
      {
        sheetId: gid,
        startRowIndex: 0,
        endRowIndex: payments.endRow,
        startColumnIndex: 0,
        endColumnIndex: payments.endCol,
      },
    ],
    spreadsheet: {
      sheets: [
        {
          properties: {
            sheetId: gid,
            title: "Payments",
            gridProperties: { rowCount: 20, columnCount: 6 },
          },
          tables: [
            {
              tableId: "tbl-pay",
              name: "Payments",
              range: {
                sheetId: gid,
                startRowIndex: payments.headerRow,
                endRowIndex: payments.endRow,
                startColumnIndex: 0,
                endColumnIndex: payments.endCol,
              },
              columnProperties: [
                { columnIndex: 0, columnName: "Name" },
                { columnIndex: 1, columnName: "ID" },
                {
                  columnIndex: 2,
                  columnName: "Amount",
                  columnType: amountType,
                },
                { columnIndex: 3, columnName: "Total", columnType: "DOUBLE" },
              ],
            },
          ],
          data: [
            {
              startRow: 0,
              startColumn: 0,
              rowData: rows.map((values) => ({ values })),
            },
          ],
        },
      ],
    },
  };
}

interface HeldItemsProps extends Partial<
  Omit<FlushClassifierProps, "judgedReads">
> {
  reads?: FlushRead[];
}

function heldItems(
  requests: GoogleRequest[],
  { reads = [paymentsRead()], ...props }: HeldItemsProps = {},
): HeldItem[] {
  return FlushClassifier.init({
    judgedReads: judgedReadsOf({ reads }),
    requests,
    dropdownStyleReset: "ask",
    forcedTraits: [],
    ...props,
  }).heldItems();
}

function cellRange({
  rowIndex,
  colIndex,
}: {
  rowIndex: number;
  colIndex: number;
}) {
  return {
    sheetId: gid,
    startRowIndex: rowIndex,
    endRowIndex: rowIndex + 1,
    startColumnIndex: colIndex,
    endColumnIndex: colIndex + 1,
  };
}

function writeCell({
  rowIndex,
  colIndex,
  userEnteredValue,
  fields = "userEnteredValue",
}: {
  rowIndex: number;
  colIndex: number;
  userEnteredValue: GoogleAppsScript.Sheets.Schema.ExtendedValue;
  fields?: string;
}): GoogleRequest {
  return {
    updateCells: {
      range: cellRange({ rowIndex, colIndex }),
      rows: [{ values: [{ userEnteredValue }] }],
      fields,
    },
  };
}

// The entered-data items, each as its request, column, row and change.
function cellChanges(items: HeldItem[]) {
  return items.flatMap((item) => {
    if (item.kind !== "enteredData") return [];
    const { requestIndex, cell, change } = item;
    return [{ requestIndex, column: cell.column, row: cell.row, change }];
  });
}

const [rentRow, depositRow, emptyRow] = payments.bodyRows;
const { name, id, amount, total } = payments.cols;
const rentId = { rowId: "pay-0001" };

function rowRange({
  startRowIndex,
  endRowIndex,
}: {
  startRowIndex: number;
  endRowIndex: number;
}) {
  return {
    sheetId: gid,
    startRowIndex,
    endRowIndex,
    startColumnIndex: 0,
    endColumnIndex: payments.endCol,
  };
}

function updateTable({
  tableId,
  columnType,
  fields = "columnProperties",
}: {
  tableId: string;
  columnType: string;
  fields?: string;
}): GoogleRequest {
  return {
    updateTable: {
      table: {
        tableId,
        columnProperties: [
          { columnIndex: 2, columnName: "Amount", columnType },
        ],
      },
      fields,
    },
  };
}

function insertColumns({
  startIndex,
  endIndex,
}: {
  startIndex: number;
  endIndex: number;
}): GoogleRequest {
  return {
    insertDimension: {
      range: { sheetId: gid, dimension: "COLUMNS", startIndex, endIndex },
    },
  };
}

// What a deleteTable of Payments holds: each entered body cell, its formulas freed.
function tableDeletedChanges(requestIndex: number) {
  const deleted = (before: string) => ({ kind: "delete", before });
  const depositRowId = { sheetRow: depositRow + 1, nameValue: "Deposit" };
  return [
    { requestIndex, column: "Name", row: rentId, change: deleted('"Rent"') },
    { requestIndex, column: "ID", row: rentId, change: deleted('"pay-0001"') },
    { requestIndex, column: "Amount", row: rentId, change: deleted("1200") },
    {
      requestIndex,
      column: "Name",
      row: depositRowId,
      change: deleted('"Deposit"'),
    },
  ];
}

const ledgerGid = 9;

// The Ledger tab, read whole: its Table's header on row 4 (index 3) fills the header zone, columns A and B; a note in D1 and a sum in B8 sit outside it.
const ledgerRows: GoogleCellData[][] = [
  [text("c:led:name"), text("c:led:amount"), empty, text("Checked")],
  [text("Money"), empty],
  [empty, text("In")],
  [text("Name"), text("Amount")],
  [text("Rent"), number(1200)],
  [text("Fee"), formula("=B5*0.1", 120)],
  [],
  [empty, formula("=SUM(B5:B6)", 1320)],
];

function ledgerUsedGridRead(): FlushRead {
  return {
    gridRanges: [{ sheetId: ledgerGid }],
    spreadsheet: {
      sheets: [
        {
          properties: {
            sheetId: ledgerGid,
            title: "Ledger",
            gridProperties: { rowCount: 10, columnCount: 5 },
          },
          tables: [
            {
              tableId: "tbl-led",
              name: "Ledger",
              range: {
                sheetId: ledgerGid,
                startRowIndex: 3,
                endRowIndex: 6,
                startColumnIndex: 0,
                endColumnIndex: 2,
              },
              columnProperties: [
                { columnIndex: 0, columnName: "Name" },
                { columnIndex: 1, columnName: "Amount", columnType: "DOUBLE" },
              ],
            },
          ],
          data: [
            {
              startRow: 0,
              startColumn: 0,
              rowData: ledgerRows.map((values) => ({ values })),
            },
          ],
        },
      ],
    },
  };
}

function ledgerDeleteHeldItems(): HeldItem[] {
  return heldItems([{ deleteSheet: { sheetId: ledgerGid } }], {
    reads: [ledgerUsedGridRead()],
  });
}

// Each held cell of a deleted tab as its Table, column and row.
function deletedCells(items: HeldItem[]) {
  return items.flatMap((item) => {
    if (item.kind !== "enteredData") return [];
    const { table, column, row } = item.cell;
    return [{ table, column, row, before: item.change.before }];
  });
}

describe("FlushClassifier.heldItems", () => {
  describe("tab deletion", () => {
    it("holds each entered cell of a Table's body as deleted, and frees its formula", () => {
      const held = deletedCells(ledgerDeleteHeldItems()).filter(
        ({ table }) => table === "Ledger",
      );
      expect(held).toEqual([
        {
          table: "Ledger",
          column: "Name",
          row: { sheetRow: 5, nameValue: "Rent" },
          before: '"Rent"',
        },
        {
          table: "Ledger",
          column: "Amount",
          row: { sheetRow: 5, nameValue: "Rent" },
          before: "1200",
        },
        {
          table: "Ledger",
          column: "Name",
          row: { sheetRow: 6, nameValue: "Fee" },
          before: '"Fee"',
        },
      ]);
    });

    it("holds a value and a formula outside any Table, by column letter and sheet row", () => {
      const held = deletedCells(ledgerDeleteHeldItems()).filter(
        ({ table }) => table === undefined,
      );
      expect(held).toEqual([
        {
          table: undefined,
          column: "D",
          row: { sheetRow: 1, nameValue: undefined },
          before: '"Checked"',
        },
        {
          table: undefined,
          column: "B",
          row: { sheetRow: 8, nameValue: undefined },
          before: "=SUM(B5:B6)",
        },
      ]);
    });

    it("leaves the header row and the head rows above it unheld over the Table's columns", () => {
      const held = ledgerDeleteHeldItems();
      expect(held.every((item) => item.kind === "enteredData")).toBe(true);
      expect(
        deletedCells(held).filter(
          ({ table, row }) =>
            table === undefined && "sheetRow" in row && row.sheetRow <= 4,
        ),
      ).toEqual([
        {
          table: undefined,
          column: "D",
          row: { sheetRow: 1, nameValue: undefined },
          before: '"Checked"',
        },
      ]);
    });

    it("holds a Table's body data inside the head rows of a Table stacked below it", () => {
      const stacked = ledgerUsedGridRead();
      const [sheet] = stacked.spreadsheet.sheets ?? [];
      sheet?.tables?.push({
        tableId: "tbl-notes",
        name: "Notes",
        range: {
          sheetId: ledgerGid,
          startRowIndex: 6,
          endRowIndex: 7,
          startColumnIndex: 0,
          endColumnIndex: 2,
        },
      });
      const held = deletedCells(
        heldItems([{ deleteSheet: { sheetId: ledgerGid } }], {
          reads: [stacked],
        }),
      ).filter(({ table }) => table === "Ledger");
      expect(held.map(({ before }) => before)).toEqual([
        '"Rent"',
        "1200",
        '"Fee"',
      ]);
    });

    it("holds each held cell as a deleteSheet delete", () => {
      const [first] = ledgerDeleteHeldItems();
      expect(first).toMatchObject({
        kind: "enteredData",
        requestIndex: 0,
        verb: "deleteSheet",
        cell: { sheetGid: ledgerGid },
        change: { kind: "delete" },
      });
    });

    it("frees a tab its used-grid read found blank", () => {
      const blank = ledgerUsedGridRead();
      const [sheet] = blank.spreadsheet.sheets ?? [];
      if (sheet !== undefined) sheet.data = [];
      expect(
        heldItems([{ deleteSheet: { sheetId: ledgerGid } }], {
          reads: [blank],
        }),
      ).toEqual([]);
    });

    it.each([
      ["no read covered", 99],
      ["only a bounded read covered", gid],
    ])("holds a tab %s as unmeasured, naming the tab", (_case, sheetGid) => {
      expect(heldItems([{ deleteSheet: { sheetId: sheetGid } }])).toEqual([
        {
          kind: "unmeasured",
          requestIndex: 0,
          verb: "deleteSheet",
          detail: `tab gid ${sheetGid}, deleted with every Table on it`,
        },
      ]);
    });
  });

  describe("entered data", () => {
    it("holds an overwrite of an entered value, by Table, column and row ID, before → after", () => {
      expect(
        heldItems([
          writeCell({
            rowIndex: rentRow,
            colIndex: amount,
            userEnteredValue: { numberValue: 900 },
          }),
        ]),
      ).toEqual([
        {
          kind: "enteredData",
          requestIndex: 0,
          verb: "updateCells",
          cell: {
            sheetGid: gid,
            table: "Payments",
            column: "Amount",
            row: rentId,
          },
          change: { kind: "overwrite", before: "1200", after: "900" },
        },
      ]);
    });

    it("holds a deleteRange of body rows per entered cell as deleted, and frees its formula", () => {
      const held = heldItems([
        {
          deleteRange: {
            range: rowRange({
              startRowIndex: rentRow,
              endRowIndex: rentRow + 1,
            }),
            shiftDimension: "ROWS",
          },
        },
      ]);
      expect(cellChanges(held)).toEqual([
        {
          requestIndex: 0,
          column: "Name",
          row: rentId,
          change: { kind: "delete", before: '"Rent"' },
        },
        {
          requestIndex: 0,
          column: "ID",
          row: rentId,
          change: { kind: "delete", before: '"pay-0001"' },
        },
        {
          requestIndex: 0,
          column: "Amount",
          row: rentId,
          change: { kind: "delete", before: "1200" },
        },
      ]);
    });

    it("holds a column deleteRange from the column ID row down per entered body cell as deleted", () => {
      const held = heldItems([
        {
          deleteRange: {
            range: {
              sheetId: gid,
              startRowIndex: 0,
              endRowIndex: payments.endRow,
              startColumnIndex: amount,
              endColumnIndex: amount + 1,
            },
            shiftDimension: "COLUMNS",
          },
        },
      ]);
      expect(cellChanges(held)).toEqual([
        {
          requestIndex: 0,
          column: "Amount",
          row: rentId,
          change: { kind: "delete", before: "1200" },
        },
      ]);
    });

    it("holds a deleteTable per entered cell of the read Table range as deleted, and frees its formulas", () => {
      const held = heldItems([{ deleteTable: { tableId: "tbl-pay" } }]);
      expect(cellChanges(held)).toEqual(tableDeletedChanges(0));
    });

    it("frees a write after a deleteTable into a cell it blanked", () => {
      const held = heldItems([
        { deleteTable: { tableId: "tbl-pay" } },
        writeCell({
          rowIndex: rentRow,
          colIndex: amount,
          userEnteredValue: { numberValue: 1 },
        }),
      ]);
      expect(held.filter((item) => item.kind !== "enteredData")).toEqual([]);
      expect(
        cellChanges(held).map((change) => change.requestIndex),
      ).not.toContain(1);
    });

    it("holds a repeatCell over an entered value and frees the empty cells it also covers", () => {
      const held = heldItems([
        {
          repeatCell: {
            range: {
              sheetId: gid,
              startRowIndex: rentRow,
              endRowIndex: payments.endRow,
              startColumnIndex: amount,
              endColumnIndex: amount + 1,
            },
            cell: { userEnteredValue: { numberValue: 0 } },
            fields: "userEnteredValue",
          },
        },
      ]);
      expect(cellChanges(held)).toEqual([
        {
          requestIndex: 0,
          column: "Amount",
          row: rentId,
          change: { kind: "overwrite", before: "1200", after: "0" },
        },
      ]);
    });

    it("holds a PASTE_FORMULA pasteData over a typed value", () => {
      const held = heldItems([
        {
          pasteData: {
            coordinate: {
              sheetId: gid,
              rowIndex: rentRow,
              columnIndex: amount,
            },
            data: "=1+1",
            delimiter: ",",
            type: "PASTE_FORMULA",
          },
        },
      ]);
      expect(cellChanges(held)).toEqual([
        {
          requestIndex: 0,
          column: "Amount",
          row: rentId,
          change: { kind: "overwrite", before: "1200", after: "=1+1" },
        },
      ]);
    });

    it("names a row with no ID by its sheet row and Name value", () => {
      const held = heldItems([
        writeCell({
          rowIndex: depositRow,
          colIndex: name,
          userEnteredValue: { stringValue: "Bond" },
        }),
      ]);
      expect(cellChanges(held)).toEqual([
        {
          requestIndex: 0,
          column: "Name",
          row: { sheetRow: depositRow + 1, nameValue: "Deposit" },
          change: { kind: "overwrite", before: '"Deposit"', after: '"Bond"' },
        },
      ]);
    });

    it("holds a cutPaste landing on entered data outside its own source", () => {
      const held = heldItems([
        {
          cutPaste: {
            source: cellRange({ rowIndex: rentRow, colIndex: amount }),
            destination: {
              sheetId: gid,
              rowIndex: depositRow,
              columnIndex: name,
            },
            pasteType: "PASTE_NORMAL",
          },
        },
      ]);
      expect(cellChanges(held)).toEqual([
        {
          requestIndex: 0,
          column: "Name",
          row: { sheetRow: depositRow + 1, nameValue: "Deposit" },
          change: { kind: "overwrite", before: '"Deposit"', after: "1200" },
        },
      ]);
    });

    it("holds a cutPaste that pastes no values as emptying its source", () => {
      const held = heldItems([
        {
          cutPaste: {
            source: cellRange({ rowIndex: rentRow, colIndex: amount }),
            destination: {
              sheetId: gid,
              rowIndex: emptyRow,
              columnIndex: amount,
            },
            pasteType: "PASTE_FORMAT",
          },
        },
      ]);
      expect(cellChanges(held)).toEqual([
        {
          requestIndex: 0,
          column: "Amount",
          row: rentId,
          change: { kind: "overwrite", before: "1200", after: "(empty)" },
        },
      ]);
    });
  });

  describe("other held kinds", () => {
    it("holds every findReplace", () => {
      expect(
        heldItems([
          {
            findReplace: {
              find: "Rent",
              replacement: "Lease",
              allSheets: true,
            },
          },
        ]),
      ).toEqual([
        {
          kind: "findReplace",
          requestIndex: 0,
          find: "Rent",
          replacement: "Lease",
        },
      ]);
    });

    it("holds a dropdown reset under ask", () => {
      expect(
        heldItems([
          updateTable({ tableId: "tbl-pay", columnType: "DROPDOWN" }),
        ]),
      ).toEqual([
        { kind: "dropdownReset", requestIndex: 0, table: "Payments" },
      ]);
    });

    it("frees a dropdown reset under allow", () => {
      expect(
        heldItems(
          [updateTable({ tableId: "tbl-pay", columnType: "DROPDOWN" })],
          {
            dropdownStyleReset: "allow",
          },
        ),
      ).toEqual([]);
    });

    it("frees a column-properties update on a Table with no dropdown, as read or as sent", () => {
      expect(
        heldItems([updateTable({ tableId: "tbl-pay", columnType: "DOUBLE" })]),
      ).toEqual([]);
    });

    it("frees a column-properties update removing the only dropdown read", () => {
      expect(
        heldItems([updateTable({ tableId: "tbl-pay", columnType: "DOUBLE" })], {
          reads: [paymentsRead({ rows: paymentsRows, amountType: "DROPDOWN" })],
        }),
      ).toEqual([]);
    });

    it("holds a dropdown reset when a read dropdown survives the update", () => {
      expect(
        heldItems(
          [updateTable({ tableId: "tbl-pay", columnType: "DROPDOWN" })],
          {
            reads: [
              paymentsRead({ rows: paymentsRows, amountType: "DROPDOWN" }),
            ],
          },
        ),
      ).toEqual([
        { kind: "dropdownReset", requestIndex: 0, table: "Payments" },
      ]);
    });

    it("frees a dropdown reset on a Table the same flush added", () => {
      expect(
        heldItems([
          {
            addTable: {
              table: {
                tableId: "tbl-new",
                name: "New",
                range: rowRange({ startRowIndex: 10, endRowIndex: 12 }),
              },
            },
          },
          updateTable({ tableId: "tbl-new", columnType: "DROPDOWN" }),
        ]),
      ).toEqual([]);
    });

    it("holds each forced trait ahead of the requests", () => {
      const trait = { table: "Payments", column: "Amount", trait: "currency" };
      expect(
        heldItems(
          [
            writeCell({
              rowIndex: rentRow,
              colIndex: amount,
              userEnteredValue: { numberValue: 1 },
            }),
          ],
          {
            forcedTraits: [trait],
          },
        )[0],
      ).toEqual({ kind: "forcedTrait", trait });
    });

    it("holds a request verb with no classification", () => {
      expect(
        heldItems([
          {
            mergeCells: {
              range: cellRange({ rowIndex: rentRow, colIndex: amount }),
            },
          },
        ]),
      ).toEqual([
        { kind: "unclassified", requestIndex: 0, verb: "mergeCells" },
      ]);
    });

    it("holds a cell on a sheet no read covered", () => {
      expect(
        heldItems([
          {
            updateCells: {
              range: {
                ...cellRange({ rowIndex: rentRow, colIndex: amount }),
                sheetId: 99,
              },
              rows: [{ values: [{ userEnteredValue: { numberValue: 1 } }] }],
              fields: "userEnteredValue",
            },
          },
        ]),
      ).toEqual([
        {
          kind: "unreadCell",
          requestIndex: 0,
          verb: "updateCells",
          cell: {
            sheetGid: 99,
            table: undefined,
            column: "C",
            row: { sheetRow: rentRow + 1, nameValue: undefined },
          },
        },
      ]);
    });

    it("holds a Table cell outside every range a read asked for", () => {
      const read = paymentsRead();
      const held = heldItems(
        [
          writeCell({
            rowIndex: emptyRow,
            colIndex: amount,
            userEnteredValue: { numberValue: 1 },
          }),
        ],
        {
          reads: [
            {
              ...read,
              gridRanges: [
                rowRange({ startRowIndex: 0, endRowIndex: emptyRow }),
              ],
            },
          ],
        },
      );
      expect(held).toEqual([
        {
          kind: "unreadCell",
          requestIndex: 0,
          verb: "updateCells",
          cell: {
            sheetGid: gid,
            table: "Payments",
            column: "Amount",
            row: { sheetRow: emptyRow + 1, nameValue: undefined },
          },
        },
      ]);
    });

    it("holds a deleteTable of a Table no read fetched as unmeasured", () => {
      expect(heldItems([{ deleteTable: { tableId: "tbl-gone" } }])).toEqual([
        expect.objectContaining({
          kind: "unmeasured",
          requestIndex: 0,
          verb: "deleteTable",
        }),
      ]);
    });

    it("frees a deleteTable of a Table the same flush added", () => {
      expect(
        heldItems([
          {
            addTable: {
              table: {
                tableId: "tbl-new",
                name: "New",
                range: rowRange({ startRowIndex: 10, endRowIndex: 12 }),
              },
            },
          },
          { deleteTable: { tableId: "tbl-new" } },
        ]),
      ).toEqual([]);
    });

    it("holds a write into a range an earlier sort reordered as unmeasured", () => {
      const held = heldItems([
        {
          sortRange: {
            range: rowRange({
              startRowIndex: rentRow,
              endRowIndex: payments.endRow,
            }),
            sortSpecs: [{ dimensionIndex: amount, sortOrder: "ASCENDING" }],
          },
        },
        writeCell({
          rowIndex: depositRow,
          colIndex: amount,
          userEnteredValue: { numberValue: 1 },
        }),
      ]);
      expect(held).toEqual([
        expect.objectContaining({
          kind: "unmeasured",
          requestIndex: 1,
          verb: "updateCells",
        }),
      ]);
    });

    it("holds an open-ended range on a tab no read sized as unmeasured", () => {
      expect(
        heldItems([
          {
            updateCells: {
              range: { sheetId: 99, startRowIndex: 0 },
              fields: "userEnteredValue",
            },
          },
        ]),
      ).toEqual([
        {
          kind: "unmeasured",
          requestIndex: 0,
          verb: "updateCells",
          detail: "an open-ended range on gid 99, a tab no read sized",
        },
      ]);
    });

    it("holds a tab's grid properties as unmeasured and frees its title", () => {
      expect(
        heldItems([
          {
            updateSheetProperties: {
              properties: { sheetId: gid, gridProperties: { rowCount: 5 } },
              fields: "gridProperties.rowCount",
            },
          },
          {
            updateSheetProperties: {
              properties: { sheetId: gid, title: "Paid" },
              fields: "title",
            },
          },
        ]),
      ).toEqual([
        {
          kind: "unmeasured",
          requestIndex: 0,
          verb: "updateSheetProperties",
          detail: "a tab's grid properties, which can drop rows or columns",
        },
      ]);
    });
  });

  describe("free", () => {
    it("frees writes into empty, formula and trimmed cells", () => {
      expect(
        heldItems([
          writeCell({
            rowIndex: depositRow,
            colIndex: amount,
            userEnteredValue: { numberValue: 5 },
          }),
          writeCell({
            rowIndex: rentRow,
            colIndex: total,
            userEnteredValue: { numberValue: 5 },
          }),
          writeCell({
            rowIndex: emptyRow,
            colIndex: amount,
            userEnteredValue: { numberValue: 5 },
          }),
        ]),
      ).toEqual([]);
    });

    it("frees a write equal to what the cell holds", () => {
      expect(
        heldItems([
          writeCell({
            rowIndex: rentRow,
            colIndex: amount,
            userEnteredValue: { numberValue: 1200 },
          }),
        ]),
      ).toEqual([]);
    });

    it("frees a mask that leaves userEnteredValue alone", () => {
      expect(
        heldItems([
          writeCell({
            rowIndex: rentRow,
            colIndex: amount,
            userEnteredValue: { numberValue: 9 },
            fields: "userEnteredFormat",
          }),
        ]),
      ).toEqual([]);
    });

    it("frees head rows and the header row", () => {
      expect(
        heldItems([
          writeCell({
            rowIndex: 0,
            colIndex: name,
            userEnteredValue: { stringValue: "c:pay:label" },
          }),
          writeCell({
            rowIndex: payments.headerRow,
            colIndex: amount,
            userEnteredValue: { stringValue: "Sum" },
          }),
        ]),
      ).toEqual([]);
    });

    it("frees a conditional-format rule update", () => {
      expect(
        heldItems([
          {
            updateConditionalFormatRule: {
              sheetId: gid,
              index: 0,
              rule: {
                ranges: [rowRange({ startRowIndex: 1, endRowIndex: 3 })],
              },
            },
          },
        ]),
      ).toEqual([]);
    });

    it("frees a column hide", () => {
      expect(
        heldItems([
          {
            updateDimensionProperties: {
              range: {
                sheetId: gid,
                dimension: "COLUMNS",
                startIndex: amount,
                endIndex: amount + 1,
              },
              properties: { hiddenByUser: true },
              fields: "hiddenByUser",
            },
          },
        ]),
      ).toEqual([]);
    });

    it("frees a conditional-format rule add", () => {
      expect(
        heldItems([
          {
            addConditionalFormatRule: {
              index: 0,
              rule: {
                ranges: [rowRange({ startRowIndex: 1, endRowIndex: 3 })],
              },
            },
          },
        ]),
      ).toEqual([]);
    });

    it("frees appends", () => {
      expect(
        heldItems([
          {
            appendCells: {
              sheetId: gid,
              rows: [
                { values: [{ userEnteredValue: { stringValue: "Fee" } }] },
              ],
              fields: "userEnteredValue",
            },
          },
          { appendDimension: { sheetId: gid, dimension: "ROWS", length: 5 } },
        ]),
      ).toEqual([]);
    });

    it("frees a write into rows or cells the same flush inserted", () => {
      expect(
        heldItems([
          {
            insertDimension: {
              range: {
                sheetId: gid,
                dimension: "ROWS",
                startIndex: rentRow,
                endIndex: rentRow + 1,
              },
            },
          },
          writeCell({
            rowIndex: rentRow,
            colIndex: amount,
            userEnteredValue: { numberValue: 1 },
          }),
          {
            insertRange: {
              range: cellRange({ rowIndex: rentRow, colIndex: id }),
              shiftDimension: "ROWS",
            },
          },
          writeCell({
            rowIndex: rentRow,
            colIndex: id,
            userEnteredValue: { stringValue: "pay-0002" },
          }),
        ]),
      ).toEqual([]);
    });

    it("frees a column move: an insert of the gap, a cut into it, and a delete of the vacated cells", () => {
      const { id, amount } = payments.cols;
      const band = (startCol: number) => ({
        sheetId: gid,
        startRowIndex: 0,
        endRowIndex: payments.endRow,
        startColumnIndex: startCol,
        endColumnIndex: startCol + 1,
      });

      expect(
        heldItems([
          { insertRange: { range: band(id), shiftDimension: "COLUMNS" } },
          {
            cutPaste: {
              source: band(amount + 1),
              destination: { sheetId: gid, rowIndex: 0, columnIndex: id },
              pasteType: "PASTE_NORMAL",
            },
          },
          {
            deleteRange: {
              range: band(amount + 1),
              shiftDimension: "COLUMNS",
            },
          },
        ]),
      ).toEqual([]);
    });

    it("frees a moveDimension and a cutPaste into a gap", () => {
      expect(
        heldItems([
          {
            moveDimension: {
              source: {
                sheetId: gid,
                dimension: "COLUMNS",
                startIndex: amount,
                endIndex: amount + 1,
              },
              destinationIndex: payments.endCol,
            },
          },
          {
            cutPaste: {
              source: cellRange({ rowIndex: rentRow, colIndex: name }),
              destination: {
                sheetId: gid,
                rowIndex: emptyRow,
                columnIndex: name,
              },
              pasteType: "PASTE_NORMAL",
            },
          },
        ]),
      ).toEqual([]);
    });
  });

  describe("shift tracking", () => {
    it("maps a write below an insertDimension back to the shifted read cell", () => {
      const held = heldItems([
        {
          insertDimension: {
            range: {
              sheetId: gid,
              dimension: "ROWS",
              startIndex: rentRow,
              endIndex: rentRow + 2,
            },
          },
        },
        writeCell({
          rowIndex: rentRow + 2,
          colIndex: amount,
          userEnteredValue: { numberValue: 1 },
        }),
      ]);
      expect(cellChanges(held)).toEqual([
        {
          requestIndex: 1,
          column: "Amount",
          row: rentId,
          change: { kind: "overwrite", before: "1200", after: "1" },
        },
      ]);
    });

    it("maps a write after a deleteDimension back to the row that moved up", () => {
      const held = heldItems([
        {
          deleteDimension: {
            range: {
              sheetId: gid,
              dimension: "ROWS",
              startIndex: rentRow,
              endIndex: rentRow + 1,
            },
          },
        },
        writeCell({
          rowIndex: rentRow,
          colIndex: name,
          userEnteredValue: { stringValue: "Bond" },
        }),
      ]);
      expect(cellChanges(held).filter((c) => c.requestIndex === 1)).toEqual([
        {
          requestIndex: 1,
          column: "Name",
          row: { sheetRow: depositRow + 1, nameValue: "Deposit" },
          change: { kind: "overwrite", before: '"Deposit"', after: '"Bond"' },
        },
      ]);
    });

    it("maps a write after a moveDimension back to the moved row", () => {
      const held = heldItems([
        {
          moveDimension: {
            source: {
              sheetId: gid,
              dimension: "ROWS",
              startIndex: rentRow,
              endIndex: rentRow + 1,
            },
            destinationIndex: depositRow + 1,
          },
        },
        writeCell({
          rowIndex: rentRow,
          colIndex: amount,
          userEnteredValue: { numberValue: 1 },
        }),
        writeCell({
          rowIndex: depositRow,
          colIndex: amount,
          userEnteredValue: { numberValue: 1 },
        }),
      ]);
      expect(cellChanges(held)).toEqual([
        {
          requestIndex: 2,
          column: "Amount",
          row: rentId,
          change: { kind: "overwrite", before: "1200", after: "1" },
        },
      ]);
    });

    it("maps a write before a backward moveDimension's source back to the row moved down", () => {
      const held = heldItems([
        {
          moveDimension: {
            source: {
              sheetId: gid,
              dimension: "ROWS",
              startIndex: depositRow,
              endIndex: depositRow + 1,
            },
            destinationIndex: rentRow,
          },
        },
        writeCell({
          rowIndex: rentRow,
          colIndex: amount,
          userEnteredValue: { numberValue: 1 },
        }),
        writeCell({
          rowIndex: depositRow,
          colIndex: amount,
          userEnteredValue: { numberValue: 1 },
        }),
      ]);
      expect(cellChanges(held)).toEqual([
        {
          requestIndex: 2,
          column: "Amount",
          row: rentId,
          change: { kind: "overwrite", before: "1200", after: "1" },
        },
      ]);
    });

    it("maps a write right of an inserted column back to the column that moved over", () => {
      const held = heldItems([
        {
          insertDimension: {
            range: {
              sheetId: gid,
              dimension: "COLUMNS",
              startIndex: name,
              endIndex: name + 1,
            },
          },
        },
        writeCell({
          rowIndex: rentRow,
          colIndex: name,
          userEnteredValue: { stringValue: "Lease" },
        }),
        writeCell({
          rowIndex: rentRow,
          colIndex: amount + 1,
          userEnteredValue: { numberValue: 1 },
        }),
      ]);
      expect(cellChanges(held)).toEqual([
        {
          requestIndex: 2,
          column: "Amount",
          row: rentId,
          change: { kind: "overwrite", before: "1200", after: "1" },
        },
      ]);
    });

    it("maps a write after a cutPaste back to the cut cell, and frees its emptied source", () => {
      const held = heldItems([
        {
          cutPaste: {
            source: cellRange({ rowIndex: rentRow, colIndex: amount }),
            destination: {
              sheetId: gid,
              rowIndex: emptyRow,
              columnIndex: amount,
            },
            pasteType: "PASTE_NORMAL",
          },
        },
        writeCell({
          rowIndex: emptyRow,
          colIndex: amount,
          userEnteredValue: { numberValue: 1 },
        }),
        writeCell({
          rowIndex: rentRow,
          colIndex: amount,
          userEnteredValue: { numberValue: 1 },
        }),
      ]);
      expect(cellChanges(held)).toEqual([
        {
          requestIndex: 1,
          column: "Amount",
          row: rentId,
          change: { kind: "overwrite", before: "1200", after: "1" },
        },
      ]);
    });

    it("shifts only the band a range insert covers", () => {
      const held = heldItems([
        {
          insertRange: {
            range: cellRange({ rowIndex: rentRow, colIndex: amount }),
            shiftDimension: "ROWS",
          },
        },
        writeCell({
          rowIndex: depositRow,
          colIndex: amount,
          userEnteredValue: { numberValue: 1 },
        }),
        writeCell({
          rowIndex: depositRow,
          colIndex: id,
          userEnteredValue: { stringValue: "pay-0002" },
        }),
        writeCell({
          rowIndex: rentRow,
          colIndex: id,
          userEnteredValue: { stringValue: "pay-0003" },
        }),
      ]);
      expect(cellChanges(held)).toEqual([
        {
          requestIndex: 1,
          column: "Amount",
          row: rentId,
          change: { kind: "overwrite", before: "1200", after: "1" },
        },
        {
          requestIndex: 3,
          column: "ID",
          row: rentId,
          change: {
            kind: "overwrite",
            before: '"pay-0001"',
            after: '"pay-0003"',
          },
        },
      ]);
    });

    it("judges a deleteTable after a column insert at the cells the insert moved the Table to", () => {
      const held = heldItems([
        insertColumns({ startIndex: name, endIndex: name + 2 }),
        { deleteTable: { tableId: "tbl-pay" } },
      ]);
      expect(cellChanges(held)).toEqual(tableDeletedChanges(1));
    });

    it("judges a deleteTable in a later flush at the cells an earlier flush's column insert moved the Table to", () => {
      const judgedReads = judgedReadsOf({ reads: [paymentsRead()] });
      const flush = (requests: GoogleRequest[]) =>
        FlushClassifier.init({
          judgedReads,
          requests,
          dropdownStyleReset: "ask",
          forcedTraits: [],
        }).heldItems();
      expect(
        flush([insertColumns({ startIndex: name, endIndex: name + 2 })]),
      ).toEqual([]);
      expect(
        cellChanges(flush([{ deleteTable: { tableId: "tbl-pay" } }])),
      ).toEqual(tableDeletedChanges(0));
    });

    it("holds a deleteTable as unmeasured once a column move split the Table", () => {
      const held = heldItems([
        {
          moveDimension: {
            source: {
              sheetId: gid,
              dimension: "COLUMNS",
              startIndex: amount,
              endIndex: amount + 1,
            },
            destinationIndex: payments.endCol + 2,
          },
        },
        { deleteTable: { tableId: "tbl-pay" } },
      ]);
      expect(held).toEqual([
        expect.objectContaining({
          kind: "unmeasured",
          requestIndex: 1,
          verb: "deleteTable",
        }),
      ]);
    });

    it("holds a dropdown reset whose read dropdown a column insert moved out of the sent column", () => {
      const held = heldItems(
        [
          insertColumns({ startIndex: id, endIndex: id + 1 }),
          updateTable({ tableId: "tbl-pay", columnType: "DOUBLE" }),
        ],
        {
          reads: [paymentsRead({ rows: paymentsRows, amountType: "DROPDOWN" })],
        },
      );
      expect(held).toEqual([
        { kind: "dropdownReset", requestIndex: 1, table: "Payments" },
      ]);
    });

    it("frees a column-properties update retyping the read dropdown where a column insert moved it", () => {
      const held = heldItems(
        [
          insertColumns({ startIndex: id, endIndex: id + 1 }),
          {
            updateTable: {
              table: {
                tableId: "tbl-pay",
                columnProperties: [
                  {
                    columnIndex: amount + 1,
                    columnName: "Amount",
                    columnType: "DOUBLE",
                  },
                ],
              },
              fields: "columnProperties",
            },
          },
        ],
        {
          reads: [paymentsRead({ rows: paymentsRows, amountType: "DROPDOWN" })],
        },
      );
      expect(held).toEqual([]);
    });
  });

  it("classifies every ModeledRequestVerb, so a new one can't go unjudged", () => {
    assertType<
      IsExactly<
        Exclude<ModeledRequestVerb, keyof typeof requestJudgements>,
        never
      >
    >(true);
  });
});

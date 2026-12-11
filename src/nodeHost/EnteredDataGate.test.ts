import { describe, expect, it } from "vitest";

import type { GoogleRequest } from "../00_Source/GoogleSheets/GoogleSheetsAPI.ts";
import { type ConfirmedList, EnteredDataGate } from "./EnteredDataGate.ts";
import type { FlushRead } from "./FlushClassifier/flushClassifierTypes.ts";

const gid = 0;
const amountCol = 2;
const spareCol = 3;

// Amount in column C, its column ID in row 0 and data from row 4; the column right of it is blank.
const amountRead: FlushRead = {
  gridRanges: [
    {
      sheetId: gid,
      startRowIndex: 0,
      endRowIndex: 6,
      startColumnIndex: 0,
      endColumnIndex: 4,
    },
  ],
  spreadsheet: {
    sheets: [
      {
        properties: {
          sheetId: gid,
          title: "Widget",
          gridProperties: { rowCount: 6, columnCount: 4 },
        },
        data: [
          {
            startRow: 4,
            startColumn: amountCol,
            rowData: [numberRow(1200), numberRow(50)],
          },
        ],
      },
    ],
  },
};

function numberRow(numberValue: number) {
  return {
    values: [
      {
        effectiveValue: { numberValue },
        userEnteredValue: { numberValue },
      },
    ],
  };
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

function writeAmount({
  rowIndex,
  numberValue,
}: {
  rowIndex: number;
  numberValue: number;
}): GoogleRequest {
  return {
    updateCells: {
      range: cellRange({ rowIndex, colIndex: amountCol }),
      rows: [{ values: [{ userEnteredValue: { numberValue } }] }],
      fields: "userEnteredValue",
    },
  };
}

function pasteAmount(data: string): GoogleRequest {
  return {
    pasteData: {
      coordinate: { sheetId: gid, rowIndex: 4, columnIndex: amountCol },
      data,
      delimiter: "\t",
      type: "PASTE_NORMAL",
    },
  };
}

const replaceAll: GoogleRequest = {
  findReplace: { find: "1", replacement: "2", allSheets: true },
};
const copyFirstAmountDown: GoogleRequest = {
  copyPaste: {
    source: cellRange({ rowIndex: 4, colIndex: amountCol }),
    destination: cellRange({ rowIndex: 5, colIndex: amountCol }),
    pasteType: "PASTE_VALUES",
  },
};
const cutFirstAmountDown: GoogleRequest = {
  cutPaste: {
    source: cellRange({ rowIndex: 4, colIndex: amountCol }),
    destination: { sheetId: gid, rowIndex: 5, columnIndex: amountCol },
  },
};
const cutAmountColumnRight: GoogleRequest = {
  cutPaste: {
    source: {
      ...cellRange({ rowIndex: 0, colIndex: amountCol }),
      endRowIndex: 6,
    },
    destination: { sheetId: gid, rowIndex: 0, columnIndex: spareCol },
  },
};

function gateHolding(confirmedList: ConfirmedList | undefined) {
  const gate = EnteredDataGate.init({
    target: "app:spreadsheet-under-test",
    confirmedList,
    dropdownStyleReset: undefined,
    hash: (input) => `hash(${input})`,
  });
  gate.integrateRead(amountRead);
  return gate;
}

interface WrittenAmountsCase {
  flushes: GoogleRequest[][];
  // Flushes landed before the column was captured.
  flushesBeforeCapture?: number;
  // Where the column stood at the capture.
  colIndex?: number;
}

// Confirms its own flushes, then lands them.
function writtenAmounts({
  flushes,
  flushesBeforeCapture = 0,
  colIndex = amountCol,
}: WrittenAmountsCase) {
  const dryRun = gateHolding(undefined);
  for (const requests of flushes) dryRun.classify({ requests });
  const send = gateHolding(dryRun.heldList);
  const landedCounts = flushes.map((requests) => {
    const landedEventCount = send.cellWrites.landedEventCount;
    send.classify({ requests }).flush(() => ({}));
    return landedEventCount;
  });
  const written = send.cellWrites.writtenIn({
    sheetGid: gid,
    colIndex,
    columnIdRowIndex: 0,
    landedEventCount:
      landedCounts[flushesBeforeCapture] ?? send.cellWrites.landedEventCount,
  });
  return Object.fromEntries(written);
}

describe("EnteredDataGate.cellWrites", () => {
  it("gives no written value before or after a request it can't measure, which may have moved any cell", () => {
    const unmeasured: GoogleRequest = {
      repeatCell: { fields: "userEnteredValue" },
    };
    expect(
      writtenAmounts({
        flushes: [
          [
            writeAmount({ rowIndex: 4, numberValue: 900 }),
            unmeasured,
            writeAmount({ rowIndex: 5, numberValue: 60 }),
          ],
        ],
      }),
    ).toEqual({});
  });

  it("gives no written value before or after a request of a kind it doesn't classify", () => {
    const unclassified: GoogleRequest = {
      mergeCells: {
        range: cellRange({ rowIndex: 4, colIndex: spareCol }),
        mergeType: "MERGE_ALL",
      },
    };
    expect(
      writtenAmounts({
        flushes: [
          [
            writeAmount({ rowIndex: 4, numberValue: 900 }),
            unclassified,
            writeAmount({ rowIndex: 5, numberValue: 60 }),
          ],
        ],
      }),
    ).toEqual({});
  });

  it("gives none for a formula repeated over a range, whose references Google shifts", () => {
    const repeatFormula: GoogleRequest = {
      repeatCell: {
        range: {
          ...cellRange({ rowIndex: 4, colIndex: amountCol }),
          endRowIndex: 6,
        },
        cell: { userEnteredValue: { formulaValue: "=A1" } },
        fields: "userEnteredValue",
      },
    };
    expect(
      writtenAmounts({
        flushes: [
          [writeAmount({ rowIndex: 4, numberValue: 900 })],
          [repeatFormula],
        ],
      }),
    ).toEqual({});
  });

  it("gives a copied or cut value, and none once a findReplace may have changed its source", () => {
    expect(writtenAmounts({ flushes: [[copyFirstAmountDown]] })).toEqual({
      5: 1200,
    });
    expect(
      writtenAmounts({ flushes: [[replaceAll, copyFirstAmountDown]] }),
    ).toEqual({});
    expect(
      writtenAmounts({ flushes: [[replaceAll, cutFirstAmountDown]] }),
    ).toEqual({ 4: "" });
  });

  it.each(["1/5/2026", "50%", "$5", "'late", "Jan 5"])(
    "gives none for pasted text Google may parse: %s",
    (data) => {
      expect(writtenAmounts({ flushes: [[pasteAmount(data)]] })).toEqual({});
    },
  );

  it("gives pasted plain text and numerals", () => {
    expect(writtenAmounts({ flushes: [[pasteAmount("late\n60")]] })).toEqual({
      4: "late",
      5: 60,
    });
  });

  it("gives what a cut of part of the column wrote before the capture", () => {
    expect(
      writtenAmounts({
        flushes: [
          [cutFirstAmountDown],
          [writeAmount({ rowIndex: 4, numberValue: 900 })],
        ],
        flushesBeforeCapture: 1,
      }),
    ).toEqual({ 4: 900, 5: 1200 });
    expect(
      writtenAmounts({
        flushes: [[cutFirstAmountDown]],
        flushesBeforeCapture: 1,
      }),
    ).toEqual({ 4: "", 5: 1200 });
  });

  it("carries writes along when the whole column was cut before the capture", () => {
    expect(
      writtenAmounts({
        flushes: [
          [
            writeAmount({ rowIndex: 4, numberValue: 900 }),
            cutAmountColumnRight,
          ],
        ],
        flushesBeforeCapture: 1,
        colIndex: spareCol,
      }),
    ).toEqual({ 4: 900 });
  });
});

describe("EnteredDataGate, a Table renamed between a send's reads", () => {
  function tableRead(name: string): FlushRead {
    return {
      gridRanges: [],
      spreadsheet: {
        sheets: [
          {
            properties: {
              sheetId: gid,
              title: "Widget",
              gridProperties: { rowCount: 6, columnCount: 4 },
            },
            tables: [
              {
                tableId: "tbl",
                name,
                range: cellRange({ rowIndex: 3, colIndex: amountCol }),
                columnProperties: [{ columnType: "DROPDOWN" }],
              },
            ],
          },
        ],
      },
    };
  }

  const retype: GoogleRequest = {
    updateTable: {
      table: { tableId: "tbl", columnProperties: [{ columnType: "TEXT" }] },
      fields: "columnProperties",
    },
  };

  it("names a held dropdown reset by the name the send first read", () => {
    const gate = gateHolding(undefined);
    gate.integrateRead(tableRead("Before"));
    gate.classify({ requests: [] });
    gate.integrateRead(tableRead("After"));
    gate.classify({ requests: [retype] });

    expect(gate.heldList.flushes[1]).toEqual([
      { kind: "dropdownReset", requestIndex: 0, table: "Before" },
    ]);
  });
});

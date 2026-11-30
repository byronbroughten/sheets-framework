import { describe, expect, it } from "vitest";

import type { CellWrite, SendGridEvent } from "./flushClassifierTypes.ts";
import { SendCellWrites } from "./SendCellWrites.ts";

function numberWrite(rowIndex: number, numberValue: number): CellWrite {
  return {
    cell: { sheetGid: 0, rowIndex, colIndex: 2 },
    after: { kind: "value", value: { numberValue } },
  };
}

function writtenAfter(events: SendGridEvent[]) {
  const cellWrites = new SendCellWrites().startFlush();
  events.forEach((event) => cellWrites.record(event));
  return cellWrites
    .landFlush()
    .writtenIn({ sheetGid: 0, colIndex: 2, columnIdRowIndex: 0, depth: 0 });
}

describe("SendCellWrites", () => {
  it("gives no written value before or after a request it can't measure, which may have moved any cell", () => {
    const written = writtenAfter([
      { kind: "write", writes: [numberWrite(4, 900)] },
      { kind: "unmeasured" },
      { kind: "write", writes: [numberWrite(5, 60)] },
    ]);

    expect([...written]).toEqual([]);
  });
});
